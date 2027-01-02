// vb6forms_draw.c - Form / Printer 的绘图方法家族：PSet / Line / Circle / Point
// 2026-10-06 新增。
//
// 为什么单开一个文件：Form/Printer 的绘图面此前**完全缺失** —— 只有 Shape/Line 控件
// （vb6forms_widget.c 那条自绘路径）。用户代码在 `Form_Paint` 里写
// `Me.PSet / Me.Line / Me.Circle / Me.Point` 时，cgen 把它们当未知 Form 成员落进
// COM dispatch 桩（cgen_expr_member_form_builtin.inc 末尾那段注释写明"运行时不可靠"），
// 于是方法既不画也不报错。
//
// HDC 来源：**本文件不答这一问**。唯一口径在 vb6forms_ctrl.c 的 vb6_ControlDrawDC
// （账 #185/#196 收口，账 #234 起这里改成问它，不再自己写第二份）：
//     1. 先问窗口属性 VB6_PaintDC —— WM_PAINT 派发期宿主已经 BeginPaint 过了
//        （cgen_form_wndproc_subclass.inc:384 与 create.inc:18 两处都 SetPropW 了），
//        此时必须用**那一张**，另 GetDC 会画到别处、且 WM_PAINT 里 GetDC 是错用法；
//     2. 否则 GetDC(hwnd)（Print/Cls 等在 WM_PAINT 之外调用的场景）。
// 非 WM_PAINT 期拿的 DC 由本文件负责 ReleaseDC，fromPaint 那张不释放。
//
// 状态存哪：绘图状态（DrawWidth / DrawStyle / FillStyle）按 HWND 存窗口属性；
// 画笔色与笔位不在这一族 —— 它们各自只有一份存储 (账 #235 / #233)。这样:
//   * 按 HWND 存 ⇒ Form 与控件天然隔离（各自 HWND），所以本文件这份 Print/Cls
//     同时是 PictureBox/Image 那两族的全部实现（账 #239: 控件那边以前另存了一套
//     "VB6_PrintX/Y" 像素光标，现已撤掉，只留转调）；
//   * 不需要给宿主模型加字段、不需要动 vb6_UserControlDesc 那三张按名桥表
//     （MEMORY 记着"加槽一律追加末尾"，能不碰就不碰）；
//   * 缺省值 = 属性不存在 = 0，各方法自己兜底成 VB6 的初始值。
//
// 单位：与 Print / TextWidth / TextHeight 同一口径 —— 坐标按**这枚窗口自己的 ScaleMode**
// 收，落到 DC 前一律过 vb6_ScaleUserToPx / vb6_ScalePxToUser（账 #237 之后本文件不再
// 自带任何 DPI 或缇的数，八档都在那一条 vb6_ScaleUnitsPerPx 里答）。
// ScaleX/ScaleY/ScaleWidth/ScaleHeight 那条线与这里共用同一批出口。
#include "vb6forms.h"
#include "vb6forms_internal.h"   // 账 #234: 取 DC 的唯一口径在那儿声明
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <math.h>
#include <wchar.h>

#ifdef _WIN32
#include <windows.h>
#include <oleauto.h>
#endif

// ============================================================
// HDC 获取（Form 与 Printer 共用的那一张）
// ============================================================
typedef struct {
    HDC dc;
    BOOL fromPaint;   // TRUE = 借的是 WM_PAINT 派发期那张, 不可 Release
} vb6_draw_dc_t;

static vb6_draw_dc_t vb6_DrawAcquire(void* hwndOrNull) {
    vb6_draw_dc_t out;
    HWND hw = (HWND)hwndOrNull;
    out.dc = NULL;
    out.fromPaint = FALSE;
    // Printer 那一路传进来的不是 HWND (由 vb6_DrawAcquirePrinter 单独处理)。
    if (!hw) return out;
    // UC 带 AutoRedraw 时唯一的绘图面是它自己的持久位图 (r->adSurf.memDC)；
    // 生成码里 UC 内部的裸 Line/PSet/Circle 仍以 host hwnd 调用 vb6_Form_Line，
    // 不接这一档就会画到屏幕 DC、下一帧 WM_PAINT 又被 adSurf 盖回底色
    // (vkVScrollPrivate/vkHScrollPrivate 的滚动条整块变灰的直接原因)。
    {
        extern HDC vb6_UC_AutoRedrawDCForHwnd(void* hw);
        HDC ucad = vb6_UC_AutoRedrawDCForHwnd(hw);
        if (ucad) { out.dc = ucad; out.fromPaint = TRUE; return out; }
    }
    // 账 #234: 「这枚窗口的绘图 DC 从哪儿来」不在本文件再答一遍 —— 派发期先问
    // VB6_PaintDC、否则 GetDC、fromPaint 那张不 Release, 这一整条口径的唯一权威是
    // vb6forms_ctrl.c 的 vb6_ControlDrawDC (账 #185/#196 收口)。以前这里另写了一份,
    // 而 check_control_dc.ps1 的名单扫不到本文件 ⇒ census 上开了一个洞。
    //
    // Fix <ucTreeView 五窗> 2026-11-07: AutoRedraw 控件/窗体的**唯一绘图面**是记忆位图
    // (VB6 语义)。此前本函数只认 PaintDC/GetDC, 于是 `Picture1.Print` 落在屏幕 DC, 而
    // `.Image` 交出去的是 VB6_AutoRedrawBmp —— 一张从没被画过的底图 (ucTreeView Agenda
    // 66 枚头像全白、avatar 读数 0 的直接来源; 真 VB6 基准 9793)。与上面 Cls / .hDC
    // 两条同口径: 记忆 DC 不算我们持有, 标 fromPaint 让 Release 跳过, 上屏交给泵。
    {
        HDC ard = (HDC)GetPropW(hw, L"VB6_AutoRedrawDC");
        if (ard) {
            out.dc = ard;
            out.fromPaint = TRUE;          /* 借来的记忆 DC: 不 Release */
            InvalidateRect(hw, NULL, FALSE);
            return out;
        }
    }
    out.dc = vb6_ControlDrawDC(hw, &out.fromPaint);
    return out;
}

static void vb6_DrawRelease(vb6_draw_dc_t* d, void* hwndOrNull) {
    if (!d->dc) return;
    if (d->fromPaint) return;     // 派发期那张由宿主 EndPaint 收尾, 不能 Release
    HWND hw = (HWND)hwndOrNull;
    if (hw) ReleaseDC(hw, d->dc);
    d->dc = NULL;
}

// ============================================================
// 绘图状态 (按 HWND 存窗口属性; 缺省 = 0 = 未设)
// ============================================================
static int32_t vb6_DrawGetI(void* hwnd, const wchar_t* name, int32_t dflt) {
    HWND hw = (HWND)hwnd;
    if (!hw) return dflt;
    intptr_t v = (intptr_t)GetPropW(hw, name);
    return (v == 0) ? dflt : (int32_t)v;
}

static void vb6_DrawSetI(void* hwnd, const wchar_t* name, int32_t v) {
    HWND hw = (HWND)hwnd;
    if (!hw) return;
    // **存裸值**: 读侧 vb6_DrawGetI 也按裸值答, 两边同一套编码。
    // "0 与从没设过不可分辨"不在编码层解, 由各属性自己的缺省档兜 (账 #233 订正:
    // 这里原先存 v+1 而读侧不减 => 写 3 读回 4, 且 Step 那一路每画一次多带 1):
    // DrawWidth 的 setter 先钳到 >=1, VB6_BackColor 的写者本来就存裸值。
    SetPropW(hw, name, (HANDLE)(INT_PTR)v);
}

// 笔位 (CurrentX / CurrentY) **只有一份存储** —— vb6forms_widget_prop.c 那对 float
// 出口。此前本文件在同一个窗口属性名上另开了一套 int32 编码: `vb6_Form_Print` 读 float、
// PSet/Line/Circle 读 int32, 两边互读必错 (账 #233)。Print 的推进量按像素存回用户单位
// 那一格由账 #237 收掉；PictureBox/Image 那两族以前在 "VB6_PrintX/Y" 上另存一份像素光标,
// 由账 #239 撤掉 —— 从此全仓的 Print/Cls 只有本文件这一份实现，笔位也就只有这一份。
static int32_t vb6_DrawCurX(HWND hw) { return (int32_t)vb6_GetCurrentX((void*)hw); }
static int32_t vb6_DrawCurY(HWND hw) { return (int32_t)vb6_GetCurrentY((void*)hw); }
static void vb6_DrawSetCurX(HWND hw, int32_t v) { vb6_SetCurrentX((void*)hw, (float)v); }
static void vb6_DrawSetCurY(HWND hw, int32_t v) { vb6_SetCurrentY((void*)hw, (float)v); }

// 画笔色**只有一份存储** (账 #235): 控件那两处 (vb6forms_ctrl.c 的 Line / 子控件回显)
// 一直问 vb6_GetControlForeColor, 而 Form 绘图家族以前自己在 VB6_DrawForeColor 上又存了一枚
// (还带一套 +1/-1) ⇒ `Me.ForeColor = vbRed` 之后**不带颜色的** PSet 画出来是黑 (实测 0 对 255)。
// 两边默认档本来就是同一个数 (未设 → 0 → vbBlack), 所以合并不引入 Fix 187 那类"0 与没设过
// 同构"的误判 —— 那条坑属于 BackColor (它默认是 BTNFACE 而不是黑, 才要 VB6_BackColorSet 哨兵)。
static COLORREF vb6_DrawForeColor(void* hwnd) {
    return vb6_ColorToColorRef(vb6_GetControlForeColor(hwnd));
}

// ============================================================
// 单位换算: 缇 <-> 像素
//   VB6 窗体默认 ScaleMode = vbTwips(1), 绘图坐标单位是**缇**。
//   MM_TEXT 下 1 像素 = 15 缇 @96dpi; 换算要按**该 DC 自己的** dpi 走, 否则
//   高 dpi 屏上整幅图缩掉一截 (与 Print 的 TextWidth 同款约束)。
// ============================================================
static int vb6_DrawScaleMode(void* hwnd) {
    // 账 #233: `VB6_ScaleMode` 的唯一写者是 vb6_SetScaleMode (账 #305 起存 val+1,
    // 因为 vbUser=0 存裸值会被读成"没设过"), 这里以前按
    // "带 +1 的编码"读 => 同一个属性名两种编码。改问账 #197 那道权威: 读法与几何
    // 换算必须同一处 (vb6_WindowScaleModeSelf)。
    return (int)vb6_WindowScaleModeSelf(hwnd);
}

// 账 #237: 这两条**只是码头**，换算本身在 vb6forms.c 的 vb6_ScaleUserToPx / vb6_ScalePxToUser
// (Fix 184 已把缇<->像素收成那一对带真实 DPI 的出口，几何 Move/SetPos、控件 Line、TextHeight
// 全走它)。以前本文件自带一份 `v * dpi / 1440` —— 那是第二套口径，而且**只认缇**:
// ScaleMode = Point/Inch/Centimeter/Millimeter 时它照缇算，差 20 倍；纵向还拿横向的 dpi。
// 现在竖/横分开交给权威，与本文件其余三件 (DC / 字体 / 色彩) 同一形状: 只问，不再自己答。
// 账 #305: vbUser(0) 那一档是**仿射**, 不是"一个单位折几个像素" —— Scale (x1,y1)-(x2,y2)
// 之后, 整块客户区的左上角/右下角分别对应 (x1,y1) / (x2,y2), 所以落笔要**先减原点**
// (ScaleLeft/ScaleTop)、**再按跨度** (ScaleWidth/ScaleHeight) 把客户区像素摊开。
// 原点与跨度都住在这枚窗口自己身上, 所以这一档只能在码头里做 —— vb6_ScaleUserToPx
// 那一对没有 hwnd, 答不了这一问; 其余六档仍交它们 (本文件不许自带第二份单位口径, S7)。
// b889: 已经问过 ScaleMode 的调用方可以把它传进来 —— Line / Circle 每条线原来每个坐标
// 各问一次 (4 次 GetProp 双问)，现在整条线问一次即可。mode==3 (Pixel) 直接按
// vb6_ScaleUserToPx 的同一舍入口径返回，省掉每坐标一次的 ScaleUnitsPerPx/DPI 分支。
static double vb6_DrawUserToPxMode(void* hwnd, double v, int vert, int mode) {
    if (mode == 3) return (double)(int)(v + (v >= 0 ? 0.5 : -0.5));
    if (mode == 0) {
        double left = 0.0, top = 0.0, sw = 0.0, sh = 0.0;
        if (vb6_UserScaleOf(hwnd, &left, &top, &sw, &sh)) {
            const double span   = vert ? sh : sw;
            const double origin = vert ? top : left;
            RECT rc; rc.left = 0; rc.top = 0; rc.right = 0; rc.bottom = 0;
            GetClientRect((HWND)hwnd, &rc);
            const double client = (double)(vert ? (rc.bottom - rc.top)
                                                : (rc.right - rc.left));
            if (span != 0.0) return (v - origin) * client / span;
            return v;
        }
    }
    return (double)vb6_ScaleUserToPx(v, mode, vert);
}

static double vb6_DrawUserToPx(void* hwnd, double v, int vert) {
    return vb6_DrawUserToPxMode(hwnd, v, vert, vb6_DrawScaleMode(hwnd));
}

// b889: GDI 画笔小缓存 (线程局部, 16 槽). 旧路径每次 Line/Circle 都 CreatePen+DeleteObject,
// 布局里网格/样条/连线每帧几千条同色线把 GDI 句柄表打穿。按 (颜色, 宽度, 圆帽) 复用；
// 槽满时轮转并删除被替换的旧画笔 (调用点用 SelectObject 恢复旧笔后再换槽，不存在仍选中的句柄)。
#ifdef _WIN32
typedef struct {
    COLORREF color;
    int width;
    int cap;
    HPEN pen;
} vb6_pen_cache_entry;
#define VB6_PEN_CACHE_SLOTS 16
static __declspec(thread) vb6_pen_cache_entry g_vb6PenCache[VB6_PEN_CACHE_SLOTS];
static __declspec(thread) unsigned g_vb6PenCacheNext = 0;

static HPEN vb6_DrawCachedPen(COLORREF c, int w, int roundCap) {
    const int cap = roundCap ? PS_ENDCAP_ROUND : 0;
    for (int i = 0; i < VB6_PEN_CACHE_SLOTS; i++) {
        vb6_pen_cache_entry* e = &g_vb6PenCache[i];
        if (e->pen && e->color == c && e->width == w && e->cap == cap) return e->pen;
    }
    HPEN pen = CreatePen(PS_SOLID | cap, w, c);
    if (!pen) return NULL;
    unsigned slot = (g_vb6PenCacheNext++) % VB6_PEN_CACHE_SLOTS;
    vb6_pen_cache_entry* e = &g_vb6PenCache[slot];
    if (e->pen) DeleteObject(e->pen);
    e->color = c;
    e->width = w;
    e->cap = cap;
    e->pen = pen;
    return pen;
}
#else
static HPEN vb6_DrawCachedPen(unsigned int c, int w, int roundCap) {
    (void)roundCap;
    return CreatePen(PS_SOLID, w, (COLORREF)c);
}
#endif

// b890: GDI 实心刷小缓存 (线程局部, 16 槽). 布局每帧的节点底板/标题条/选中引脚标签
// 都是同几枚颜色的 Line ..., BF，旧路径每次 CreateSolidBrush+DeleteObject。调用点在
// 归还旧刷之后才返回，槽满轮转删除的刷子不会仍被选中；Cls/底色重刷的 FillRect 不选刷。
#ifdef _WIN32
typedef struct {
    COLORREF color;
    HBRUSH brush;
} vb6_brush_cache_entry;
#define VB6_BRUSH_CACHE_SLOTS 16
static __declspec(thread) vb6_brush_cache_entry g_vb6BrushCache[VB6_BRUSH_CACHE_SLOTS];
static __declspec(thread) unsigned g_vb6BrushCacheNext = 0;

static HBRUSH vb6_DrawCachedBrush(COLORREF c) {
    for (int i = 0; i < VB6_BRUSH_CACHE_SLOTS; i++) {
        vb6_brush_cache_entry* e = &g_vb6BrushCache[i];
        if (e->brush && e->color == c) return e->brush;
    }
    HBRUSH br = CreateSolidBrush(c);
    if (!br) return NULL;
    unsigned slot = (g_vb6BrushCacheNext++) % VB6_BRUSH_CACHE_SLOTS;
    vb6_brush_cache_entry* e = &g_vb6BrushCache[slot];
    if (e->brush) DeleteObject(e->brush);
    e->color = c;
    e->brush = br;
    return br;
}
#else
static HBRUSH vb6_DrawCachedBrush(unsigned int c) {
    return CreateSolidBrush((COLORREF)c);
}
#endif

static double vb6_DrawPxToUserMode(void* hwnd, double px, int vert, int mode) {
    if (mode == 0) {
        double left = 0.0, top = 0.0, sw = 0.0, sh = 0.0;
        if (vb6_UserScaleOf(hwnd, &left, &top, &sw, &sh)) {
            const double span   = vert ? sh : sw;
            const double origin = vert ? top : left;
            RECT rc; rc.left = 0; rc.top = 0; rc.right = 0; rc.bottom = 0;
            GetClientRect((HWND)hwnd, &rc);
            const double client = (double)(vert ? (rc.bottom - rc.top)
                                                : (rc.right - rc.left));
            if (client != 0.0) return origin + px * span / client;
            return origin;
        }
    }
    return vb6_ScalePxToUser(px, mode, vert);
}

static double vb6_DrawPxToUser(void* hwnd, double px, int vert) {
    return vb6_DrawPxToUserMode(hwnd, px, vert, vb6_DrawScaleMode(hwnd));
}

// ============================================================
// SCALE —— 设自定义坐标系 (VB6 的 vbUser)
//   Scale (x1, y1)-(x2, y2) : 把客户区的左上角/右下角分别钉成 (x1,y1) / (x2,y2),
//                             即 ScaleLeft=x1 ScaleTop=y1 ScaleWidth=x2-x1 ScaleHeight=y2-y1
//   Scale (不带坐标)        : 复位 —— 回到 VB6 的缺省坐标系 (缇), 原点归零
// ============================================================
void vb6_Form_Scale(void* hwnd, int32_t hasXY, double x1, double y1, double x2, double y2) {
    if (!hwnd) return;
    if (!hasXY) {
        vb6_ClearUserScale(hwnd);
        vb6_SetScaleMode(hwnd, 1);   // vbTwips = VB6 的缺省
        return;
    }
    // 跨度按 VB6 语义就是**终点减起点** (可以为负 —— 负跨度等于把那根轴翻过来, 与 VB6 同;
    // 上面那对仿射不假设正负)。先存跨度再切 vbUser: vb6_SetScaleMode 见到非 0 会作废
    // 自定义坐标系, 顺序反了就把刚设好的那套清掉。
    vb6_SetUserScale(hwnd, x1, y1, x2 - x1, y2 - y1);
    vb6_SetScaleMode(hwnd, 0);       // vbUser
}

// ============================================================
// PSET —— 画一个点。VB6 签名: PSet [Step] (x, y) [color]
//   省略 color 时用 ForeColor; Step 为真时坐标相对 (CurrentX, CurrentY)。
//   PSet (不带坐标) = 用 ForeColor 画 CurrentX/CurrentY 一点。
// ============================================================
void vb6_Form_PSet(void* hwnd, int32_t step, int32_t hasXY,
                   double x, double y, int32_t hasColor, int32_t color) {
    HWND hw = (HWND)hwnd;
    int cx = vb6_DrawCurX(hw);
    int cy = vb6_DrawCurY(hw);
    int px = hasXY ? (int)x : cx;
    int py = hasXY ? (int)y : cy;
    if (step) { px += cx; py += cy; }        // Step: 相对当前笔位
    // PSet 总会移动笔位 (VB6 语义)
    int nx = hasXY ? px : cx;
    int ny = hasXY ? py : cy;
    vb6_DrawSetCurX(hw, nx);
    vb6_DrawSetCurY(hw, ny);

    vb6_draw_dc_t d = vb6_DrawAcquire(hwnd);
    if (!d.dc) return;
    double dx = vb6_DrawUserToPx(hwnd, px, 0);
    double dy = vb6_DrawUserToPx(hwnd, py, 1);
    COLORREF c = hasColor ? vb6_ColorToColorRef(color) : vb6_DrawForeColor(hwnd);
    SetPixelV(d.dc, (int)dx, (int)dy, c);
    vb6_DrawRelease(&d, hwnd);
}

// ============================================================
// POINT —— 读回某点颜色。VB6: Point(x, y) -> Long (RGB 或 -1)
// ============================================================
int32_t vb6_Form_Point(void* hwnd, double x, double y) {
    vb6_draw_dc_t d = vb6_DrawAcquire(hwnd);
    if (!d.dc) return -1;
    double dx = vb6_DrawUserToPx(hwnd, x, 0);
    double dy = vb6_DrawUserToPx(hwnd, y, 1);
    COLORREF c = GetPixel(d.dc, (int)dx, (int)dy);
    vb6_DrawRelease(&d, hwnd);
    return (int32_t)c;   // 已经是 0x00BBGGRR, 与 VB6 的 Point 返回同序
}

// ============================================================
// LINE —— 画线。VB6 签名:
//   Line -(x1,y1)-(x2,y2) [, color] [, B][F]
//   Line -Step(x,y)- [, color] [, B][F]
//   Line [Step] (x1,y1) [Step] -(x2,y2) [, color] [, B][F]
// B/C/F 是**语法旗标**, parser (账 #220) 已折成位值: B=1 矩形、C=2 椭圆、F=4 填充,
// 按字母逐个置位 ⇒ BF=5、CF=6。位口径与 vb6_ControlLine 是同一张表 (账 #221)。
// ⚠ RTL 这边**不按名字认** —— 认名字会误伤用户自己的变量 `B`。
// 不带终点时 = 画到 CurrentX/CurrentY, 并把笔位移到起点 (VB6 语义)。
// ============================================================
void vb6_Form_Line(void* hwnd,
                   int32_t step1, int32_t has1, double x1, double y1,
                   int32_t step2, int32_t has2, double x2, double y2,
                   int32_t hasColor, int32_t color,
                   int32_t style) {
    HWND hw = (HWND)hwnd;
    // b889: 显式绝对坐标 (has1&&has2&&!step1&&!step2，布局样条/网格/连线全是这一形)
    // 不读 CurrentX/Y —— 旧路径每段多两枚 GetPropW。
    int cx = 0, cy = 0;
    if (!has1 || step1 || !has2 || step2) {
        cx = vb6_DrawCurX(hw);
        cy = vb6_DrawCurY(hw);
    }

    int ax, ay, bx, by;
    if (has1) { ax = (int)x1; ay = (int)y1; if (step1) { ax += cx; ay += cy; } }
    else      { ax = cx; ay = cy; }
    if (has2) { bx = (int)x2; by = (int)y2; if (step2) { bx += cx; by += cy; } }
    else      { bx = cx; by = cy; }

    // 终点省略 (To) ⇒ 画完后笔位回到起点; 终点显式 ⇒ 笔位落在终点。
    int endX = has2 ? bx : ax;
    int endY = has2 ? by : ay;

    vb6_draw_dc_t d = vb6_DrawAcquire(hwnd);
    if (!d.dc) return;
    const int scaleMode = vb6_DrawScaleMode(hwnd);
    double pax = vb6_DrawUserToPxMode(hwnd, ax, 0, scaleMode);
    double pay = vb6_DrawUserToPxMode(hwnd, ay, 1, scaleMode);
    double pbx = vb6_DrawUserToPxMode(hwnd, bx, 0, scaleMode);
    double pby = vb6_DrawUserToPxMode(hwnd, by, 1, scaleMode);

    COLORREF c = hasColor ? vb6_ColorToColorRef(color) : vb6_DrawForeColor(hwnd);
    int w = vb6_DrawGetI(hw, L"VB6_DrawWidth", 1);
    if (w < 1) w = 1;
    HPEN pen = vb6_DrawCachedPen(c, w, w > 1);
    HGDIOBJ oldPen = pen ? SelectObject(d.dc, pen) : NULL;

    // style 位值: B=1 矩形 / C=2 椭圆 / F=4 填充。任一位置位就不是"线段"。
    if (style & 0x7) {
        int wantEllipse = (style & 0x2) != 0;
        int wantFill    = (style & 0x4) != 0;
        HBRUSH br = NULL;
        HGDIOBJ oldBr = NULL;
        if (wantFill) {
            // F: 用当前前景色实心填充。B 与之同时给 = 填色 + 同色边框。
            br = vb6_DrawCachedBrush(c);
            if (br) oldBr = SelectObject(d.dc, br);
        } else {
            oldBr = SelectObject(d.dc, GetStockObject(NULL_BRUSH));
        }
        if (wantEllipse) {
            // Rectangle 的右/下边是**不画**的 (exclusive), 椭圆要 +1 才闭合。
            Ellipse(d.dc, (int)pax, (int)pay, (int)pbx + 1, (int)pby + 1);
        } else {
            Rectangle(d.dc, (int)pax, (int)pay, (int)pbx, (int)pby);
        }
        if (oldBr) SelectObject(d.dc, oldBr);
        /* b890: 实心刷归线程局部缓存，不删 */
    } else {
        MoveToEx(d.dc, (int)pax, (int)pay, NULL);
        LineTo(d.dc, (int)pbx, (int)pby);
    }

    if (oldPen) SelectObject(d.dc, oldPen);
    /* b889: 画笔归线程局部缓存，不删 */
    vb6_DrawRelease(&d, hwnd);

    vb6_DrawSetCurX(hw, endX);
    vb6_DrawSetCurY(hw, endY);
}

// ============================================================
// CIRCLE —— 画圆/椭圆。VB6 签名:
//   Circle [Step] (x, y), radius [, color] [, start] [, end] [, aspect]
//   Circle 用**画笔的当前位置**当圆心 (不传 x,y 时)。radius 必给。
//   aspect = 纵/横比 (1.0 = 正圆), 不给则由 DrawWidth/DrawHeight 比例算。
//   start/end 是弧度 (VB6 用弧度!), 给了就画弧。
// ============================================================
void vb6_Form_Circle(void* hwnd,
                     int32_t step, int32_t hasXY, double x, double y,
                     double radius,
                     int32_t hasColor, int32_t color,
                     int32_t hasStart, double startAngle,
                     int32_t hasEnd, double endAngle,
                     int32_t hasAspect, double aspect) {
    HWND hw = (HWND)hwnd;
    int cx = 0, cy = 0;
    if (!hasXY || step) {
        cx = vb6_DrawCurX(hw);
        cy = vb6_DrawCurY(hw);
    }
    int ccx = hasXY ? (int)x : cx;
    int ccy = hasXY ? (int)y : cy;
    if (step) { ccx += cx; ccy += cy; }

    if (radius < 0) radius = -radius;

    // 画完笔位落在圆心 (VB6 语义)
    vb6_DrawSetCurX(hw, ccx);
    vb6_DrawSetCurY(hw, ccy);

    vb6_draw_dc_t d = vb6_DrawAcquire(hwnd);
    if (!d.dc) return;
    const int scaleMode = vb6_DrawScaleMode(hwnd);
    double dcx = vb6_DrawUserToPxMode(hwnd, ccx, 0, scaleMode);
    double dcy = vb6_DrawUserToPxMode(hwnd, ccy, 1, scaleMode);
    double r = vb6_DrawUserToPxMode(hwnd, radius, 0, scaleMode);
    // 半径要按**纵横**两个方向各算一次: VB6 的 Circle 传的是缇单位下的半径,
    // 落在 DC 上是椭圆 (除非 aspect=1 且 hwnd 方正)。
    double ry = r;
    if (hasAspect && aspect > 0) ry = r / aspect;
    int left   = (int)(dcx - r);
    int top    = (int)(dcy - ry);
    int right  = (int)(dcx + r);
    int bottom = (int)(dcy + ry);

    COLORREF c = hasColor ? vb6_ColorToColorRef(color) : vb6_DrawForeColor(hwnd);
    int w = vb6_DrawGetI(hw, L"VB6_DrawWidth", 1);
    if (w < 1) w = 1;
    HPEN pen = vb6_DrawCachedPen(c, w, 0);
    HGDIOBJ oldPen = pen ? SelectObject(d.dc, pen) : NULL;
    HGDIOBJ oldBr  = SelectObject(d.dc, GetStockObject(NULL_BRUSH));

    if (hasStart || hasEnd) {
        // 弧: VB6 给的是弧度, 且 0 在**正右**、逆时针为正 (VB6 的坐标系 y 向下,
        // 所以这里 y 取负 ⇒ 视觉上逆时针)。
        double a0 = hasStart ? startAngle : 0.0;
        double a1 = hasEnd ? endAngle : 6.283185307179586;
        int nseg = 64;
        int px = (int)(dcx + r * cos(a0));
        int py = (int)(dcy - ry * sin(a0));
        MoveToEx(d.dc, px, py, NULL);
        for (int i = 1; i <= nseg; i++) {
            double t = a0 + (a1 - a0) * ((double)i / nseg);
            px = (int)(dcx + r * cos(t));
            py = (int)(dcy - ry * sin(t));
            LineTo(d.dc, px, py);
        }
    } else {
        Ellipse(d.dc, left, top, right, bottom);
    }

    SelectObject(d.dc, oldBr);
    if (oldPen) SelectObject(d.dc, oldPen);
    /* b889: 画笔归线程局部缓存，不删 */
    vb6_DrawRelease(&d, hwnd);
}

// ============================================================
// CLS —— 清掉绘图表面。Form 上等价于用 BackColor 填满客户区。
// ============================================================

// VB6 语义: Cls 清的是**运行期绘图** (PSet/Line/Print...), 不清 Picture 属性 ——
// 设计期背景图在 Cls 之后依然在。此前 ARDC 分支把记忆位图整幅填成 BackColor,
// 3DMenu 窗体那张 1024x768 淡紫底图在第一帧 Me.Cls 就被抹掉, 从此只剩 BackColor。
// 口径与 WM_ERASEBKGND 那条同款: 仅收 OBJ_BITMAP 档, 0,0 起 SRCCOPY。
static void vb6_Cls_RestoreFormPicture(HDC hdc, HWND hw) {
    HANDLE hPic = GetPropW(hw, L"VB6_Picture");
    if (!hPic || GetObjectType((HGDIOBJ)hPic) != OBJ_BITMAP) return;
    BITMAP bmP;
    if (!GetObjectW((HGDIOBJ)hPic, sizeof(bmP), &bmP)) return;
    HDC mcP = CreateCompatibleDC(hdc);
    if (!mcP) return;
    HBITMAP obP = (HBITMAP)SelectObject(mcP, (HBITMAP)hPic);
    BitBlt(hdc, 0, 0, bmP.bmWidth, bmP.bmHeight, mcP, 0, 0, SRCCOPY);
    SelectObject(mcP, obP);
    DeleteDC(mcP);
}

// Fix <ucTreeView 五窗> 2026-11-07: AutoRedraw 表面是唯一绘图面 —— 改 BackColor 时
// VB6 会把记忆位图重刷成新底色 (Picture 仍在时按 Cls 同口径补画回去)。此前 setter 只
// 存属性 + Invalidate, 记忆位图停在创建时那一版 => `Picture1.BackColor = pastel` 之后
// `Picture1.Print` 的底色仍是 F0F0F0, `.Image` 交出去的也是旧图 (Agenda 头像实测)。
void vb6_AutoRedrawRepaintBackground(void* hwnd) {
    HWND hw = (HWND)hwnd;
    HDC ar;
    RECT rc;
    HBRUSH br;
    if (!hw) return;
    ar = (HDC)GetPropW(hw, L"VB6_AutoRedrawDC");
    if (!ar) return;
    GetClientRect(hw, &rc);
    br = vb6_DrawCachedBrush(vb6_ColorToColorRef(vb6_GetControlBackColor(hwnd)));
    if (br) FillRect(ar, &rc, br);
    vb6_Cls_RestoreFormPicture(ar, hw);
    InvalidateRect(hw, NULL, FALSE);
}

void vb6_Form_Cls(void* hwnd) {
    HWND hw = (HWND)hwnd;
    if (!hw) return;
    // Fix <c3-menu3d> 2026-10-07: AutoRedraw 窗体/控件的 Cls 必须清**记忆位图**
    // (VB6 语义: ARDC 是唯一绘图表面), 而不是屏幕 DC。此前 vb6_DrawAcquire 落
    // GetDC(窗口) → 每 tick 一次全屏 BackColor 刷屏, 下一次 WM_PAINT 又把 ARDC
    // (带着上一帧残影) 整幅 blit 回来 —— 图标重影 + 剧烈闪烁 (3DMenu 实测)。
    HDC ar = (HDC)GetPropW(hw, L"VB6_AutoRedrawDC");
    if (ar) {
        RECT rcA;
        GetClientRect(hw, &rcA);
        HBRUSH brA = vb6_DrawCachedBrush(vb6_ColorToColorRef(vb6_GetControlBackColor(hwnd)));
        if (brA) FillRect(ar, &rcA, brA);
        vb6_Cls_RestoreFormPicture(ar, hw);   // Cls 不清 Picture (VB6 语义)
        InvalidateRect(hw, NULL, FALSE);   // 上屏交给泵 (与 .hDC 那条同口径, 不擦底)
        vb6_DrawSetCurX(hw, 0);
        vb6_DrawSetCurY(hw, 0);
        return;
    }
    vb6_draw_dc_t d = vb6_DrawAcquire(hwnd);
    if (!d.dc) return;
    RECT rc;
    GetClientRect(hw, &rc);
    // 背景色问唯一那份存储 (vb6_GetControlBackColor)，不在这里再答一遍:
    // 上面那句"0 与没设过同构"的坑正是 Fix 187 —— 黑色存进窗口属性就是 NULL，
    // 按值判空会把 BackColor = vbBlack 读成"未设置"而回落成按钮面 (实测控件那户
    // Cls 之后取像素 0 对 15790320)。账 #239: 控件的 Cls 现在转调这里，所以这一问
    // 两边共用；Form 自己那一路还到不了 (Me.Cls 落 COM 兜底，见账 #232)。
    HBRUSH br = vb6_DrawCachedBrush(vb6_ColorToColorRef(vb6_GetControlBackColor(hwnd)));
    if (br) FillRect(d.dc, &rc, br);
    vb6_Cls_RestoreFormPicture(d.dc, hw);     // 同上: Cls 不清 Picture
    vb6_DrawRelease(&d, hwnd);
    vb6_DrawSetCurX(hw, 0);
    vb6_DrawSetCurY(hw, 0);
}

// ============================================================
// PRINT —— 在笔位上落一行文字，再把笔位推到下一行。
//   VB6 的 Print 没有坐标实参: 落点恒取 CurrentX/CurrentY，行末 CurrentX 归零。
// 账 #237: 这条以前住在 vb6forms.c，四件都是**自己答**的 —— 自己 GetDC、无条件 ReleaseDC
// (派发期那张 BeginPaint 的 DC 它从不问，所以在 _Paint 里 Print 落不进那一轮)、
// 字体不选 (拿 DC 默认字体，不是这枚窗体的 Font)、颜色不 SetTextColor、
// 落点把「用户单位」当「像素」直接递出去，推进笔位又把一个像素数存回用户单位那份存储里
// (实测缇档 Print 一行 = CurrentY + 16，而同一枚窗体自己答 TextHeight = 240)。
// 现在四件都问家族已有的权威: DC = vb6_DrawAcquire (账 #234)、字体 = vb6_ControlFont
// (账 #200)、色 = vb6_DrawForeColor (账 #235)、单位 = vb6_DrawUserToPx / vb6_DrawPxToUser
// (本文件账 #237 那两条码头)。
// 推进量刻意取**刚写那串字的 GetTextExtentPoint32W().cy** —— 那正是 vb6_ControlTextHeight
// 量的同一个量，所以「Print 之后 CurrentY 的增量 == Me.TextHeight(同一串)」这条判据是两条路
// 真汇合，不是各写一遍凑出来的相等。空 Print = 一个空行，取字体行高。
// ============================================================
void vb6_Form_Print(void* hwnd, void* bstrText) {
    HWND hw = (HWND)hwnd;
    BSTR text = (BSTR)bstrText;
    if (!hw) return;
    int len = text ? (int)SysStringLen(text) : 0;
    vb6_draw_dc_t d = vb6_DrawAcquire(hwnd);
    if (!d.dc) return;
    if (getenv("C3_FPP_TRACE")) {
        HDC ar = (HDC)GetPropW(hw, L"VB6_AutoRedrawDC");
        fprintf(stderr, "[PRN] hw=%p dc=%p ar=%p fromPaint=%d pxDC=%08lx pxAR=%08lx\n",
                (void*)hw, (void*)d.dc, (void*)ar, (int)d.fromPaint,
                (unsigned long)GetPixel(d.dc, 5, 5),
                ar ? (unsigned long)GetPixel(ar, 5, 5) : 0UL);
        fflush(stderr);
    }
    HFONT hFont = vb6_ControlFont(hw);
    HFONT hOld = hFont ? (HFONT)SelectObject(d.dc, hFont) : NULL;
    SetBkMode(d.dc, TRANSPARENT);
    SetTextColor(d.dc, vb6_DrawForeColor(hwnd));
    double xUser = (double)vb6_GetCurrentX(hwnd);
    double yUser = (double)vb6_GetCurrentY(hwnd);
    int linePx = 0;
    // b891: Print 的 x/y 落点与行高推进共用一次 ScaleMode 查询（原每次换算各问一次，
    // 一条 Print 共问 3 次 GetPropW）；算术仍走同一对权威码头。
    int mode = vb6_DrawScaleMode(hwnd);
    if (len > 0) {
        SIZE sz;
        TextOutW(d.dc, (int)vb6_DrawUserToPxMode(hwnd, xUser, 0, mode),
                         (int)vb6_DrawUserToPxMode(hwnd, yUser, 1, mode), text, len);
        if (GetTextExtentPoint32W(d.dc, text, len, &sz)) linePx = sz.cy;
    } else {
        TEXTMETRICW tm;
        if (GetTextMetricsW(d.dc, &tm)) linePx = tm.tmHeight;
    }
    if (hOld) SelectObject(d.dc, hOld);
    vb6_DrawRelease(&d, hwnd);
    vb6_SetCurrentX(hwnd, 0.0f);
    vb6_SetCurrentY(hwnd, (float)(yUser + vb6_DrawPxToUserMode(hwnd, (double)linePx, 1, mode)));
}

// ============================================================
// 绘图状态读侧 (cgen 的 `Me.DrawWidth` 打这里；笔位与画笔色都不在这一族 ——
// 账 #233: 读写两侧都登记在 cgen_util_ctrl.cpp 的那两张表里, 且**成对**；
// 账 #235: 画笔色改问唯一那份存储, 所以这里**不再有** ForeColor 的读写出入口。
// 与上面各方法同源: 状态按 HWND 存窗口属性, 缺省兜底成 VB6 初始值。
// ============================================================
int32_t vb6_Form_DrawGetWidth(void* hwnd)     { return vb6_DrawGetI(hwnd, L"VB6_DrawWidth", 1); }

// 写侧。**登记进 cgen 的写侧表才是这条通路生效的唯一办法** —— 赋值语句发 C 时先问
// getControlPropWriteFn(Form, 名), 没登记就退化成"把读函数当左值" (C2106, 实测)。
// 编码口径与读侧同一套: 存裸值, "没设过"由各自的缺省档 / 钳位负责 (见 vb6_DrawSetI)。
void vb6_Form_DrawSetWidth(void* hwnd, int32_t w) {
    if (w < 1) w = 1;
    vb6_DrawSetI(hwnd, L"VB6_DrawWidth", w);
}

// ============================================================
// Printer 版: 同一批方法, 走 g_printerDC (b996/b997: per-Printer-slot state).
// 为什么不复用上面的 HWND 路径: Printer 的 DC 与绘图状态都归 Printer 槽
// (vb6rtl_system.c 的 vb6_PrinterState, 经 DrawGet/Set 读写), 没有 HWND 可挂属性。
// b997: DrawStyle/DrawMode/FillStyle/FillColor and Printer.Font are now consumed
// by PSet/Line/Circle here instead of being stored-only.
// ============================================================
void* vb6_Printer_hDC(void);   /* vb6rtl_system.c */
void* vb6_Printer_FontHandle(void* dc);   /* b997: current slot Printer.Font HFONT */
int32_t vb6_Printer_DrawGetStyle(void);
int32_t vb6_Printer_DrawGetFillStyle(void);
int32_t vb6_Printer_DrawGetFillColor(void);
int32_t vb6_Printer_DrawGetMode(void);
int32_t vb6_Printer_GetFillExplicit(void);

/* b997: DrawMode (vbCopyPen..vbWhiteness) -> GDI ROP2 code. */
static int vb6_PrnRop2(int32_t mode) {
    switch (mode) {
    case 1:  return R2_BLACK;
    case 2:  return R2_NOTMERGEPEN;
    case 3:  return R2_MASKNOTPEN;
    case 4:  return R2_NOTCOPYPEN;
    case 5:  return R2_MASKPENNOT;
    case 6:  return R2_NOT;
    case 7:  return R2_XORPEN;
    case 8:  return R2_NOTMASKPEN;
    case 9:  return R2_MASKPEN;
    case 10: return R2_NOTXORPEN;
    case 11: return R2_NOP;
    case 12: return R2_MERGENOTPEN;
    case 13: return R2_COPYPEN;
    case 14: return R2_MERGEPENNOT;
    case 15: return R2_MERGEPEN;
    case 16: return R2_WHITE;
    default: return R2_COPYPEN;
    }
}

/* b997: DrawStyle (vbSolid..vbTransparent) -> GDI pen style. Wide pens only
   support solid lines in GDI (VB6 behaves the same: >1 falls back to solid). */
static DWORD vb6_PrnPenStyle(int32_t drawStyle, int w) {
    if (w > 1) return PS_SOLID;
    switch (drawStyle) {
    case 1:  return PS_DASH;
    case 2:  return PS_DOT;
    case 3:  return PS_DASHDOT;
    case 4:  return PS_DASHDOTDOT;
    case 5:  return PS_NULL;
    default: return PS_SOLID;
    }
}

static HPEN vb6_PrnMakePen(COLORREF c, int w, int32_t drawStyle) {
    return CreatePen(vb6_PrnPenStyle(drawStyle, w), w, c);
}

/* b998: GDI's PS_DASH/PS_DOT/... are silently reduced to solid for pens wider
   than 1px. VB6 keeps the dashed appearance at any DrawWidth by scaling the
   dash pattern with the pen width (dash=3w, gap=w, dot=w, ...). We emit that
   pattern ourselves as solid short segments along the polyline; the caller's
   SetROP2 (DrawMode) still applies to every segment. */
static const int vb6_PrnDashUnits[5][8] = {
    {3, 1, 0, 0, 0, 0, 0, 0},   /* 1 = vbDash      */
    {1, 1, 0, 0, 0, 0, 0, 0},   /* 2 = vbDot       */
    {3, 1, 1, 1, 0, 0, 0, 0},   /* 3 = vbDashDot   */
    {3, 1, 1, 1, 1, 1, 0, 0},   /* 4 = vbDashDotDot */
    {1, 0, 0, 0, 0, 0, 0, 0}    /* 5 = vbInvisible */
};
static int vb6_PrnDashCount(int32_t ds) {
    switch (ds) {
    case 1: return 2;
    case 2: return 2;
    case 3: return 4;
    case 4: return 6;
    default: return 0;
    }
}
static int vb6_PrnWideDashed(int w, int32_t ds) {
    return (w > 1 && ds >= 1 && ds <= 4);
}
static void vb6_PrnPointAt(const POINT* pts, int n, double s, POINT* out) {
    double acc = 0.0;
    for (int i = 1; i < n; i++) {
        double dx = (double)pts[i].x - pts[i - 1].x;
        double dy = (double)pts[i].y - pts[i - 1].y;
        double seg = sqrt(dx * dx + dy * dy);
        if (seg <= 0.0) continue;
        if (s <= acc + seg || i == n - 1) {
            double t = (s - acc) / seg;
            if (t < 0.0) t = 0.0;
            if (t > 1.0) t = 1.0;
            out->x = (LONG)(pts[i - 1].x + dx * t + (dx >= 0 ? 0.5 : -0.5));
            out->y = (LONG)(pts[i - 1].y + dy * t + (dy >= 0 ? 0.5 : -0.5));
            return;
        }
        acc += seg;
    }
    *out = pts[n - 1];
}
static void vb6_PrnDrawDashedPath(HDC dc, const POINT* pts, int n,
                                  int w, int32_t ds, COLORREF c) {
    const int* units = vb6_PrnDashUnits[ds - 1];
    int cnt = vb6_PrnDashCount(ds);
    double total = 0.0, unit = (double)(w > 1 ? w : 1), s;
    int k = 0, on = 1, step = 0;
    HPEN pen = CreatePen(PS_SOLID, w, c);
    HGDIOBJ oldPen = pen ? SelectObject(dc, pen) : NULL;
    POINT a, bp;
    if (!oldPen || n < 2) {
        if (oldPen) SelectObject(dc, oldPen);
        if (pen) DeleteObject(pen);
        return;
    }
    for (int i = 1; i < n; i++) {
        double dx = (double)pts[i].x - pts[i - 1].x;
        double dy = (double)pts[i].y - pts[i - 1].y;
        total += sqrt(dx * dx + dy * dy);
    }
    if (total <= 0.0) { SelectObject(dc, oldPen); DeleteObject(pen); return; }
    for (s = 0.0; s < total && step < 100000; ) {
        double len = (double)units[k % cnt] * unit;
        double e = s + len;
        if (e > total) e = total;
        if (on && e > s) {
            vb6_PrnPointAt(pts, n, s, &a);
            vb6_PrnPointAt(pts, n, e, &bp);
            MoveToEx(dc, a.x, a.y, NULL);
            LineTo(dc, bp.x, bp.y);
        }
        s = e;
        on = !on;
        k++;
        step++;
    }
    SelectObject(dc, oldPen);
    DeleteObject(pen);
}

/* b997: FillStyle (0 solid, 1 transparent, 2..7 hatch) -> brush.
   NULL means hollow: caller selects NULL_BRUSH and does not delete it. */
static HBRUSH vb6_PrnFillBrush(int32_t fillStyle, int32_t fillColor) {
    COLORREF fc = vb6_ColorToColorRef(fillColor);
    switch (fillStyle) {
    case 0: return CreateSolidBrush(fc);
    case 2: return CreateHatchBrush(HS_HORIZONTAL, fc);
    case 3: return CreateHatchBrush(HS_VERTICAL, fc);
    case 4: return CreateHatchBrush(HS_BDIAGONAL, fc);
    case 5: return CreateHatchBrush(HS_FDIAGONAL, fc);
    case 6: return CreateHatchBrush(HS_CROSS, fc);
    case 7: return CreateHatchBrush(HS_DIAGCROSS, fc);
    default: return NULL;
    }
}

void vb6_Printer_PSet(int32_t step, int32_t hasXY, double x, double y,
                      int32_t hasColor, int32_t color) {
    HDC dc = (HDC)vb6_Printer_hDC();
    int cx, cy, px, py, fg, w;
    COLORREF c;
    if (!dc) return;
    cx = vb6_Printer_DrawGetCurrentX();
    cy = vb6_Printer_DrawGetCurrentY();
    px = hasXY ? (int)x : cx;
    py = hasXY ? (int)y : cy;
    if (step) { px += cx; py += cy; }
    if (hasXY) {
        vb6_Printer_DrawSetCurrentX(px);
        vb6_Printer_DrawSetCurrentY(py);
    }
    fg = vb6_Printer_DrawGetForeColor();
    c = hasColor ? vb6_ColorToColorRef(color)
                 : (fg != -1 ? vb6_ColorToColorRef(fg) : RGB(0, 0, 0));
    w = vb6_Printer_DrawGetWidth();
    if (w <= 1) {
        SetPixelV(dc, px, py, c);
        return;
    }
    {
        int oldRop = SetROP2(dc, vb6_PrnRop2(vb6_Printer_DrawGetMode()));
        HBRUSH br = CreateSolidBrush(c);
        HGDIOBJ ob = br ? SelectObject(dc, br) : NULL;
        int r = w / 2;
        Ellipse(dc, px - r, py - r, px - r + w, py - r + w);
        if (br) { SelectObject(dc, ob); DeleteObject(br); }
        SetROP2(dc, oldRop);
    }
}

int32_t vb6_Printer_Point(double x, double y) {
    HDC dc = (HDC)vb6_Printer_hDC();
    if (!dc) return -1;
    return (int32_t)GetPixel(dc, (int)x, (int)y);
}

void vb6_Printer_Line(int32_t step1, int32_t has1, double x1, double y1,
                      int32_t step2, int32_t has2, double x2, double y2,
                      int32_t hasColor, int32_t color,
                      int32_t style) {
    HDC dc = (HDC)vb6_Printer_hDC();
    int cx, cy, ax, ay, bx, by, fg, w, oldRop;
    int32_t ds, fs, fc;
    COLORREF c;
    HPEN pen;
    HGDIOBJ oldPen;
    HFONT hf;
    HGDIOBJ hOldF;
    if (!dc) return;
    cx = vb6_Printer_DrawGetCurrentX();
    cy = vb6_Printer_DrawGetCurrentY();
    ax = has1 ? (int)x1 : cx;
    ay = has1 ? (int)y1 : cy;
    bx = has2 ? (int)x2 : cx;
    by = has2 ? (int)y2 : cy;
    if (step1) { ax += cx; ay += cy; }
    if (step2) { bx += cx; by += cy; }
    vb6_Printer_DrawSetCurrentX(has2 ? bx : ax);
    vb6_Printer_DrawSetCurrentY(has2 ? by : ay);
    fg = vb6_Printer_DrawGetForeColor();
    c = hasColor ? vb6_ColorToColorRef(color)
                 : (fg != -1 ? vb6_ColorToColorRef(fg) : RGB(0, 0, 0));
    w = vb6_Printer_DrawGetWidth();
    ds = vb6_Printer_DrawGetStyle();
    fs = vb6_Printer_DrawGetFillStyle();
    fc = vb6_Printer_DrawGetFillColor();
    oldRop = SetROP2(dc, vb6_PrnRop2(vb6_Printer_DrawGetMode()));
    hf = (HFONT)vb6_Printer_FontHandle((void*)dc);
    hOldF = hf ? SelectObject(dc, hf) : NULL;
    pen = vb6_PrnMakePen(c, w, ds);
    oldPen = pen ? SelectObject(dc, pen) : NULL;
    // style 位值与 Form 版同一张表: B=1 矩形 / C=2 椭圆 / F=4 填充。
    // Only ONE read of the 0x2 mask here (same as vb6_Form_Line), reused below.
    int wantEllipse = (style & 0x2) != 0;
    if (style & 0x7) {
        // b997: F=4 fill uses FillStyle/FillColor once either was set; untouched
        // Printer keeps the legacy foreground-colour solid fill.
        HBRUSH br = NULL;
        if (style & 0x4) {
            if (vb6_Printer_GetFillExplicit()) br = vb6_PrnFillBrush(fs, fc);
            else br = CreateSolidBrush(c);
        }
        if (vb6_PrnWideDashed(w, ds)) {
            /* Fill first with a NULL pen, then stroke the dashed outline. */
            HGDIOBJ op = SelectObject(dc, GetStockObject(NULL_PEN));
            HGDIOBJ ob = br ? SelectObject(dc, br) : SelectObject(dc, GetStockObject(NULL_BRUSH));
            if (wantEllipse) Ellipse(dc, ax, ay, bx + 1, by + 1);
            else            Rectangle(dc, ax, ay, bx, by);
            if (br) { SelectObject(dc, ob); DeleteObject(br); }
            SelectObject(dc, op);
            if (wantEllipse) {
                POINT pts[129];
                double cx = ((double)ax + bx + 1) * 0.5;
                double cy = ((double)ay + by + 1) * 0.5;
                double rx = ((double)(bx + 1 - ax)) * 0.5;
                double ry = ((double)(by + 1 - ay)) * 0.5;
                for (int i = 0; i <= 128; i++) {
                    double t = 6.283185307179586 * ((double)i / 128.0);
                    pts[i].x = (LONG)(cx + rx * cos(t));
                    pts[i].y = (LONG)(cy + ry * sin(t));
                }
                vb6_PrnDrawDashedPath(dc, pts, 129, w, ds, c);
            } else {
                POINT pts[4];
                pts[0].x = ax; pts[0].y = ay;
                pts[1].x = bx; pts[1].y = ay;
                pts[2].x = bx; pts[2].y = by;
                pts[3].x = ax; pts[3].y = by;
                vb6_PrnDrawDashedPath(dc, pts, 4, w, ds, c);
            }
        } else {
            HGDIOBJ ob = br ? SelectObject(dc, br) : SelectObject(dc, GetStockObject(NULL_BRUSH));
            if (wantEllipse) Ellipse(dc, ax, ay, bx + 1, by + 1);
            else            Rectangle(dc, ax, ay, bx, by);
            if (br) { SelectObject(dc, ob); DeleteObject(br); }
        }
    } else if (vb6_PrnWideDashed(w, ds)) {
        POINT pts[2];
        pts[0].x = ax; pts[0].y = ay;
        pts[1].x = bx; pts[1].y = by;
        vb6_PrnDrawDashedPath(dc, pts, 2, w, ds, c);
    } else {
        MoveToEx(dc, ax, ay, NULL);
        LineTo(dc, bx, by);
    }
    if (oldPen) SelectObject(dc, oldPen);
    if (pen) DeleteObject(pen);
    if (hOldF) SelectObject(dc, hOldF);
    if (hf) DeleteObject(hf);
    SetROP2(dc, oldRop);
}

void vb6_Printer_Circle(int32_t step, int32_t hasXY, double x, double y,
                        double radius, int32_t hasColor, int32_t color,
                        int32_t hasStart, double startAngle,
                        int32_t hasEnd, double endAngle,
                        int32_t hasAspect, double aspect) {
    HDC dc = (HDC)vb6_Printer_hDC();
    int cx, cy, ccx, ccy, fg, w, oldRop;
    COLORREF c;
    double ry;
    HPEN pen;
    HGDIOBJ oldPen;
    HFONT hf;
    HGDIOBJ hOldF;
    if (!dc) return;
    cx = vb6_Printer_DrawGetCurrentX();
    cy = vb6_Printer_DrawGetCurrentY();
    ccx = hasXY ? (int)x : cx;
    ccy = hasXY ? (int)y : cy;
    if (step) { ccx += cx; ccy += cy; }
    vb6_Printer_DrawSetCurrentX(ccx);
    vb6_Printer_DrawSetCurrentY(ccy);
    if (radius < 0) radius = -radius;
    fg = vb6_Printer_DrawGetForeColor();
    c = hasColor ? vb6_ColorToColorRef(color)
                 : (fg != -1 ? vb6_ColorToColorRef(fg) : RGB(0, 0, 0));
    w = vb6_Printer_DrawGetWidth();
    ry = (hasAspect && aspect > 0) ? radius / aspect : radius;
    oldRop = SetROP2(dc, vb6_PrnRop2(vb6_Printer_DrawGetMode()));
    hf = (HFONT)vb6_Printer_FontHandle((void*)dc);
    hOldF = hf ? SelectObject(dc, hf) : NULL;
    pen = vb6_PrnMakePen(c, w, vb6_Printer_DrawGetStyle());
    oldPen = pen ? SelectObject(dc, pen) : NULL;
    if (hasStart || hasEnd) {
        double a0 = hasStart ? startAngle : 0.0;
        double a1 = hasEnd ? endAngle : 6.283185307179586;
        HGDIOBJ oldBr = SelectObject(dc, GetStockObject(NULL_BRUSH));
        if (vb6_PrnWideDashed(w, vb6_Printer_DrawGetStyle())) {
            POINT pts[65];
            for (int i = 0; i <= 64; i++) {
                double t = a0 + (a1 - a0) * ((double)i / 64.0);
                pts[i].x = (LONG)(ccx + radius * cos(t));
                pts[i].y = (LONG)(ccy - ry * sin(t));
            }
            vb6_PrnDrawDashedPath(dc, pts, 65, w, vb6_Printer_DrawGetStyle(), c);
        } else {
            for (int i = 0; i <= 64; i++) {
                double t = a0 + (a1 - a0) * ((double)i / 64.0);
                int px = (int)(ccx + radius * cos(t));
                int py = (int)(ccy - ry * sin(t));
                if (i == 0) MoveToEx(dc, px, py, NULL); else LineTo(dc, px, py);
            }
        }
        SelectObject(dc, oldBr);
    } else {
        HBRUSH br = NULL;
        if (vb6_Printer_GetFillExplicit())
            br = vb6_PrnFillBrush(vb6_Printer_DrawGetFillStyle(),
                                  vb6_Printer_DrawGetFillColor());
        if (vb6_PrnWideDashed(w, vb6_Printer_DrawGetStyle())) {
            HGDIOBJ op = SelectObject(dc, GetStockObject(NULL_PEN));
            HGDIOBJ ob = br ? SelectObject(dc, br) : SelectObject(dc, GetStockObject(NULL_BRUSH));
            Ellipse(dc, (int)(ccx - radius), (int)(ccy - ry),
                    (int)(ccx + radius), (int)(ccy + ry));
            if (br) { SelectObject(dc, ob); DeleteObject(br); }
            SelectObject(dc, op);
            {
                POINT pts[129];
                for (int i = 0; i <= 128; i++) {
                    double t = 6.283185307179586 * ((double)i / 128.0);
                    pts[i].x = (LONG)(ccx + radius * cos(t));
                    pts[i].y = (LONG)(ccy - ry * sin(t));
                }
                vb6_PrnDrawDashedPath(dc, pts, 129, w, vb6_Printer_DrawGetStyle(), c);
            }
        } else {
            HGDIOBJ ob = br ? SelectObject(dc, br) : SelectObject(dc, GetStockObject(NULL_BRUSH));
            Ellipse(dc, (int)(ccx - radius), (int)(ccy - ry),
                    (int)(ccx + radius), (int)(ccy + ry));
            if (br) { SelectObject(dc, ob); DeleteObject(br); }
        }
    }
    if (oldPen) SelectObject(dc, oldPen);
    if (pen) DeleteObject(pen);
    if (hOldF) SelectObject(dc, hOldF);
    if (hf) DeleteObject(hf);
    SetROP2(dc, oldRop);
}
