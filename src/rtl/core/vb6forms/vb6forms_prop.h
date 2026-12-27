#pragma once
// vb6forms_prop.h - 控件属性读写 (P7.5)：Text/Caption、Value、Visible、Enabled、位置大小、字体、前景背景色
// 由 vb6forms.h 伞头按固定顺序 include，不要单独使用
// 内容 = 拆分前 vb6forms.h 第 142~203 行，逐行未改

#include <stdint.h>

#ifdef __cplusplus
extern "C" {
#endif

// ============================================================
// 控件属性读写 (P7.5)
// ============================================================

// Text/Caption属性 (TextBox/Label/CommandButton/Form)
// 返回BSTR (调用者负责vb6_SysFreeString释放, 或直接传给函数)
// Fix 150: 返回类型必须是 wchar_t* 而非 void* —— 代码生成的
// vb6_ComPackValue 走 C11 _Generic, void* 会落入 default 分支被当成
// 对象指针打包成 VT_DISPATCH, OLEAUT32 解引用假接口指针即崩
// (NewTab 主题下拉选择 0xC0000005 实测)。wchar_t* 才会命中
// VariantString 分支打包为 VT_BSTR。
wchar_t* vb6_GetControlText(void* hwnd);
void vb6_SetControlText(void* hwnd, void* bstr);

// Value属性 (CheckBox/OptionButton: 0=Unchecked, 1=Checked, 2=Grayed)
int vb6_GetCheckValue(void* hwnd);
void vb6_SetCheckValue(void* hwnd, int value);
// 账 #128-b: OptionButton 单开一对 —— VB6 那边它的 Value 是 Boolean(读回 -1/0)，
// 而 CheckBox 的是三态 Integer；写侧必须把非 0 折回 BST_CHECKED(1)，因为 BM_SETCHECK 不吃 -1。
int vb6_GetOptionValue(void* hwnd);
void vb6_SetOptionValue(void* hwnd, int value);
// CommandButton.Value (Boolean): 读按下态 / 写 True 发一次 BN_CLICKED 触发 Click。
int vb6_GetCommandValue(void* hwnd);
void vb6_SetCommandValue(void* hwnd, int value);

// Visible属性
int vb6_GetControlVisible(void* hwnd);
void vb6_SetControlVisible(void* hwnd, int visible);

// Enabled属性
int vb6_GetControlEnabled(void* hwnd);
void vb6_SetControlEnabled(void* hwnd, int enabled);

// C29-SL-l（账 #143）: VB6 的 `控件.SetFocus`。之前这一形从没登记过，两形（带括号与不带括号）
// 都落进 vb6_ComCall(裸 HWND, L"SetFocus", NULL, 0) —— 原生控件槽里是句柄不是 IDispatch，
// 于是编得过、链接得过、跑起来一声不响。RTL 就一句 SetFocus(hwnd)（焦点属于线程输入队列，
// 与窗口可见/激活无关，所以无头跑里也真能拿到 —— C29-SL-g 的 SimStdEvent kind=4 走同一条路，
// 实测会发 WM_SETFOCUS）。拿不到焦点时原生就是回 NULL 什么都不做，本项目不伪造、不重试。
void vb6_SetControlFocus(void* hwnd);

// 窗体裸名 `ZOrder`（= `Me.ZOrder`）：`.frm` 里不带接收者写 `ZOrder` 是窗体自己的方法
// (Outlook2013 frmInbox:753/895/964 三处，弹菜单前把窗体提到最前)。名字在符号表里查不到，
// 从前直接发 `ZOrder()` ⇒ LNK2019 未解析外部符号。position 0 = 提到最前 (缺省)，1 = 压到最后。
// 只动窗体的 z 序，不激活、不移动、不改尺寸 —— 与 VB6 的 Form.ZOrder 同一口径。
void vb6_FormZOrder(void* hwnd, int position);

// 账 #171（C29-FS-h）：单选钮那一条 `BN_CLICKED` 该不该升成 VB6 的 `Click` —— 口径只留这一处。
// 实测（探针 `.build/ck171c`，两头证人：VB 侧 `Value` 与 OS 侧 `BM_GETCHECK`）：`BS_AUTORADIOBUTTON`
// 在**焦点进入**时也会替父窗发一条 `BN_CLICKED`，而那一刻它自己**并没有被勾上**；真点击（含 `BM_CLICK`）
// 那条到达时它已经是勾上的。VB6 里 `Click` 只在「用户选了这一枚」时发生 ⇒ 判据 = 通知的来路自己勾上没有。
// 与 `btnfocus` 夹具的 `BF-noclick` 同一条口径（那一格早已钉「焦点移动不许算成点击」，只是单选钮这一型
// 连通知号都是 `BN_CLICKED`，光按 `code` 筛不掉）。只管 `BS_TYPEMASK == BS_AUTORADIOBUTTON`：
// 复选框取消勾选是一次正经 `Click`，不能跟着筛。返回 0 = 这条通知不许升成 `Click`。
int vb6_RadioClickCounts(void* hwndFrom);

// 账 (C3 事件语义 / TeeChart 示例): 「正在建控件」这道门。
// 实测口径（真 VB6 探针 .temp/evprobe，Form_Load 里逐句记日志）：
//   · CheckBox 的 Value **真变化**（0→1、1→2）发 Click，同值赋值静默；
//   · OptionButton 只在 False→True 这一跳发 Click（True→True / True→False 都不发）；
//   · HScrollBar/VScrollBar 的 Value 真变化只发 Change（不发 Scroll），同值静默。
// VB6 在**设计期属性灌入**（CreateControls 里的 Value/Min/Max）时一声都不发；
// 生成码原有模块内静态 vb6_formLoading_<form> 只挡 WM_COMMAND，WM_HSCROLL 没有门。
// 这里把同一件事记到窗体窗口属性上（值 1/2，SetPropW(…,0)=删属性），两族共用。
void vb6_Form_SetLoading(void* hwndForm, int loading);
int  vb6_Form_IsLoading(void* hwndAny);

// P11.8: Position/Size attributes (all visible controls, in pixels)
// VB6 uses twips internally, but Win32 uses pixels; RTL handles conversion
double vb6_GetControlLeft(void* hwnd);
void vb6_SetControlLeft(void* hwnd, double left);
double vb6_GetControlTop(void* hwnd);
void vb6_SetControlTop(void* hwnd, double top);
double vb6_GetControlWidth(void* hwnd);
void vb6_SetControlWidth(void* hwnd, double width);
double vb6_GetControlHeight(void* hwnd);
void vb6_SetControlHeight(void* hwnd, double height);

// 账 #230: 控件几何的 VB 侧读数（详见 vb6forms_ctrl.c 那段注释）。四个 getter 与 Move
// 都问这一处，**没有第二份存储**。写侧三个来路：属性赋值、Move、建窗（设计值）。
enum { VB6_GEOM_LEFT = 0, VB6_GEOM_TOP = 1, VB6_GEOM_WIDTH = 2, VB6_GEOM_HEIGHT = 3 };
void vb6_GeomCacheWrite(void* hwnd, int slot, int value, int32_t mode);
double vb6_GeomCacheRead(void* hwnd, int slot, int actualPx, int32_t mode, double fallback);
// Fix 162a: obj.Move l[,t[,w[,h]]] —— twips 进; mask 位 1=L 2=T 4=W 8=H, 缺失位不变
void vb6_ControlMove(void* hwnd, double l, double t, double w, double h, int mask);
// 账 (prjNewAniGif): 工程内 UserControl **实例** 作 `With` 目标时的 `.Move`
// (容器 Extender 方法, .ctl 类里没有) —— 四个位置参数全给, 内部按 mask=15 落地。
void vb6_UCInstMove(void* hwnd, double l, double t, double w, double h);
void vb6_ControlRefresh(void* hwnd);
// `obj.ZOrder [position]` —— 控件/窗体语言级方法, 0=置顶(缺省) 1=置底。
// 与 vb6_FormZOrder 同一口径 (SetWindowPos, 不激活/不移动/不改尺寸); 入参可以是
// OCX 控件对象 (vb6_hwnd_<name>), 内部换回该控件在窗体里的顶层代表窗。
void vb6_ControlZOrder(void* hwnd, int position);

// P11.8: hWnd attribute (read-only, returns the Win32 HWND as pointer)
void* vb6_GetControlHwnd(void* hwnd);

// P13.1: Font properties (all visible controls with text)
// FontName: returns BSTR (caller responsible for SysFreeString)
void* vb6_GetControlFontName(void* hwnd);
void vb6_SetControlFontName(void* hwnd, void* bstrName);
// C29-SL-q（账 #154）: 设计期那一条 —— 字体名是生成码里的 C 字面量，不是 BSTR。
void vb6_SetControlFontNameW(void* hwnd, const wchar_t* name);
// FontSize: returns VB6 Single (points) as float
float vb6_GetControlFontSize(void* hwnd);
void vb6_SetControlFontSize(void* hwnd, float sizePt);
// C29-SL-p 判据证人（不是 VB6 属性）：窗口真在用的字体像素高度。
// 字号那条判据只问自存的数就是自洽假绿，得同时问窗口一次（#148 那条教训）。
int vb6_ControlFontPixelHeight(void* hwnd);
// FontBold: VB6 True=-1, False=0
int vb6_GetControlFontBold(void* hwnd);
void vb6_SetControlFontBold(void* hwnd, int bold);
// FontItalic
int vb6_GetControlFontItalic(void* hwnd);
void vb6_SetControlFontItalic(void* hwnd, int italic);
// FontUnderline
int vb6_GetControlFontUnderline(void* hwnd);
void vb6_SetControlFontUnderline(void* hwnd, int underline);
// FontStrikethrough
int vb6_GetControlFontStrikethrough(void* hwnd);
void vb6_SetControlFontStrikethrough(void* hwnd, int strike);

/* 第三百六十三刀: 窗口销毁时回收「我们给它存的那张」字体。
   每枚控件建窗时都造一份自己的 HFONT（不能共享，见 vb6forms.c 那段注释），
   而删除只发生在「换字体」那一站 ⇒ 反复 Load/Unload 每轮漏一枚 GDI 字体句柄，
   几千轮后 CreateFontIndirectW 失败 → 退回 stock DEFAULT_GUI_FONT（Segoe UI 9pt）。 */
void vb6_ControlFontsReleaseTree(void* rootHwnd);

// P13.2: ForeColor/BackColor (all visible controls)
// getter/setter 存的、读的恒是 **VB6 Long 原值** (0x00BBGGRR；系统色 = 0x80000000|n 的
// 32 位负值)，本对出口**不做翻译** —— VB 代码读回必须仍是那个负值。
int vb6_GetControlForeColor(void* hwnd);
void vb6_SetControlForeColor(void* hwnd, int color);
int vb6_GetControlBackColor(void* hwnd);
void vb6_SetControlBackColor(void* hwnd, int color);

// 账 #305 第394刀: VB6 Graphical OptionButton/CheckBox (Style=1) 的唯一自绘出口 (填 BackColor +
// 按 BM_GETCHECK 画凸/凹仿选中态)。生成代码经控件子类的 WM_PAINT 调它 (见 cgen_form_wndproc_subclass.inc)。
void vb6_PaintGraphicalButton(HWND hwnd);

// ============================================================
// 唯一出口: **VB6 颜色值 → 实际 COLORREF**
//   · 系统色 `&H80000000& Or n` (n ∈ [0..30]) → GetSysColor(n)；
//   · 其余（含非系统色的正/负值）按 COLORREF 语义取低 24 位 (0x00BBGGRR)。
// RTL 内**不许**再出现第二份符号/系统色判据：任何要拿 COLORREF 造刷/设 DC 色的地方
// 一律转调本函数（测地表见 scripts/check_color_ref_authority.ps1）。
// ============================================================
COLORREF vb6_ColorToColorRef(int vbColor);

// Fix 187: WM_CTLCOLORSTATIC 统一应用 — 子控件 Set 过 VB6_BackColor 时
// 应用 Fore/Back 色并返回背景刷; 未设色返回 0 (调用方走 DefWindowProcW)。
// 主窗体 WndProc (生成代码) 与 SSTab 容器子类共用。
LRESULT vb6_ApplyCtlColorStatic(HDC hdc, HWND child);

// Fix 162f-extlist: WM_CTLCOLORBTN 统一答复 (Button 类子控件要背景刷) ——
// CheckBox/OptionButton 返回 HOLLOW_BRUSH (透明); Frame(BS_GROUPBOX) 返回
// **父窗底色的实心刷** (经典 groupbox 标题的 FillRect 底, 空刷会露出自身白底)。
// 同族调用方: 生成窗体 WndProc 的 WM_CTLCOLORBTN 分支 + Frame 子类化过程。
LRESULT vb6_CtlColorBtnBrush(HWND child, HWND parent);


#ifdef __cplusplus
}
#endif
