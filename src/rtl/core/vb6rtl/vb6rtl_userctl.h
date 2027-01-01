#pragma once
// vb6rtl_userctl.h - UserControl/PropertyPage 宿主内建对象 (Fix 105)
//
// 背景: VB6 UserControl 工程 (Charts 2020 等) 的 .ctl/.pag 代码里直接引用
// UserControl.* / Ambient.* / Extender.* / PropertyPage.* 内建对象。
// 生成 C 把它们发射为裸标识符 vb6_UserControl_ScaleWidth / vb6_Ambient_Font /
// vb6_Extender_Left / vb6_PropertyPage_hwnd 等, 此前无任何声明 → C2065。
//
// 本头提供「每进程单实例」的宿主状态: 对单窗体 + 同屏多实例不精确 (多实例
// 共享一份宿主状态), 但让真实工程先可编译运行; 实例化宿主是后续特性块。
// 同时提供 StdFont 具体类 (生成代码把 UserControl.Font 强转为 vb6_cls_StdFont*
// 做 With 成员写) 与 Picture1.Line 的 B/BF 模式常量、HitResult 常量。

#include "vb6rtl_bstr.h"
#include "vb6rtl_variant.h"   // Fix 224: 下面要用 vb6_VARIANT / vb6_VariantToDouble

#ifdef __cplusplus
extern "C" {
#endif

// --- Font 对象 (VB6 stdole.StdFont 的最小 C 形态) ---
// Fix 109: 生成代码对 UserControl.Font 既有对象用法 (裸名作为 vb6_ComIface_Font*
// 实参传给控件绘制函数), 又有成员用法 (`.Bold` / `.Size + 8` / `.Name`)。
// 因此这里给出**完整结构体**, 并把 vb6_ComIface_Font 定义为它 —— 生成代码对该
// 类型只有前向 typedef, 这里补齐定义不冲突. 成员用数值/字符串真实类型, 与
// 生成代码 bBold(int16_t) = Font.Bold; Font.Bold = -1; Font.Size + 8 一致.
typedef struct vb6_ComIface_Font {
    BSTR    Name;
    float   Size;
    int16_t Bold;
    int16_t Italic;
    int16_t Underline;
    int16_t Strikethrough;
    int32_t Weight;
    int32_t Charset;
    /* 账 #305 第二百七十六刀: VB6 的 IFont 还答一枚 `hFont` (= 这八档折算出来的
       GDI 句柄; 靶工程 Common/Common.bas:1012 的 CreateGDIFontFromOLEFont 就靠它,
       它 GetObjectAPI(Font.hFont, LenB(LF), LF) 把 LOGFONT 抄出来再自己 CreateFontIndirect)。
       句柄是**派生量**, 而写侧没有钩子 —— `vb6_UC_FontField` 交的是字段地址、cgen 也
       直接发 `f->Bold = x`、`vb6_UC_FontAssign` 逐档覆写, 三条写路都不通知任何人 ——
       所以缓存自带一份八档快照: 每次被问先比快照, 不一致才作废重建。
       刻意不叫 hFont: 那会让用户代码的 `Font.hFont` 有被发成结构体字段直读的风险
       (那条路上句柄格还没被填过)。所有权见 vb6_UC_FontHFont 的注释。 */
    void*   hFontCache;        /* HFONT, NULL = 还没造过 */
    float   hFontSigSize;      /* 造出 hFontCache 时那八档的快照 (名字存副本, 不借指针) */
    int16_t hFontSigBold;
    int16_t hFontSigItalic;
    int16_t hFontSigUnderline;
    int16_t hFontSigStrike;
    int32_t hFontSigWeight;
    int32_t hFontSigCharset;
    wchar_t hFontSigFace[32];  /* 32 = LF_FACESIZE; 本头不含 wingdi.h, 故写死这一枚常量 */
} vb6_ComIface_Font;

// 旧名保留 (Fix 105 引入), 供既有生成代码/注释引用.
typedef vb6_ComIface_Font vb6_cls_StdFont;

// --- UserControl 宿主 ---
extern int32_t vb6_UserControl_ScaleWidth;   // 用户坐标宽度
extern int32_t vb6_UserControl_ScaleHeight;  // 用户坐标高度
extern int32_t vb6_UserControl_ScaleMode;    // 1=Twip 3=Pixel
// ucSlider (Proyecto1.vbp): UserControl.DrawWidth (VB6 缺省 1; 与 ScaleWidth 同族,
// push/pop 按实例存取). 绘制本身走 GDI+, 该值只承载宿主状态.
extern int32_t vb6_UserControl_DrawWidth;
// 账 #305 第445刀 (EnumProc 后新探的 VB6-WebBrowser.ctl:301-302 `UserControl.CurrentX = sngX`):
// VB6 UserControl.CurrentX / CurrentY 是绘制游标 (Single, 可读写, 单位随 ScaleMode)。cgen 的
// host-pseudo 通路把裸赋值发成 `vb6_UserControl_CurrentX = <float>;`，此前既无 extern 声明又无
// 定义 → C2065。与 ScaleWidth/DrawWidth 同档: 进程级可读写槽承载宿主状态即可 (本 RTL 的
// UserControl.Line/Circle 绘制方法本就是 no-op, 由重绘路径负责成像, 故写处不额外 MoveToEx DC)。
// 类型取 float 对齐 VB6 Single 与生成的 `= sngX` (sngX As Single)。
extern float vb6_UserControl_CurrentX;
extern float vb6_UserControl_CurrentY;
extern void*   vb6_UserControl_hDC;          // 绘制 DC (Windowless: 容器客户区 DC)
// Fix <vbeclipse>: UserControl.HasDC (ucTab.ctl:89 `HasDC = UserControl.HasDC`).
// VB6 语义 = 当前是否有可用绘制 DC; 生成代码按**变量**读 (vb6_ret_HasDC = ...),
// 故用宏而不是函数, 与 hDC 的赋值点天然同步 (无需在 uc_host.c 各赋值处维护).
#define vb6_UserControl_HasDC (vb6_UserControl_hDC ? 1 : 0)
// 账 #180 (B19): 容器 HWND 必须是**指针宽度**。此前它是 int32_t, 而写入点递进来的是
// HWND (x64 = 64 位) ⇒ 高 32 位当场丢掉; 语料里 VBFlexGrid.ctl 把它直接当 HWND 传给
// MapWindowPoints / GetWindowLongW (实测产物 5 处), 那是把截断后的值交给窗口管理器。
// 与 vb6_UserControl_hWnd / _hDC 同档 (两者本来就是 void*)。
extern void*   vb6_UserControl_ContainerHwnd;// 容器 HWND (指针宽度)
extern int16_t vb6_UserControl_Enabled;
extern int32_t vb6_UserControl_MousePointer;
extern void*   vb6_UserControl_MouseIcon;
extern int32_t vb6_UserControl_OLEDropMode;
// 账 #305 第380刀: UserControl.Name (仿 Fix 255 BackStyle)。宿主伪成员表补了 name 行
// (Vb6Type::String -> BSTR, 拼写归一 + 类型权威); 无容器运行期读空即可满足编译 (与
// BackColor/BackStyle 同档, 真实值来自容器实例名)。此前 demo CheckBoxCombo.ctl 的
// `MsgBox ..., UserControl.Name` 走 hostPseudo 兜底拼 vb6_UserControl_Name 而 RTL 无此
// 全局 => C2065 x2 (836/915)。
extern BSTR vb6_UserControl_Name;
// Fix 154-B: UserControl 其余宿主属性 (VBFlexGrid.ctl 设计期/宿主状态成员).
// 生成代码经 M22 host-pseudo-object 路径发射为 `vb6_UserControl_<Prop>`;
// 无容器运行期读空/写 no-op 即可满足编译 (Standard EXE 里 UserControl 由宿主
// 驱动, 这些成员的真实值来自容器). 命名大小写与 cIdent 保持一致.
extern void*   vb6_UserControl_Picture;        // IPictureDisp* (Set 读写)
extern void*   vb6_UserControl_MaskPicture;    // IPictureDisp* 透明遮罩图
extern void*   vb6_UserControl_Image;          // IPictureDisp* 当前绘制位图
extern int32_t vb6_UserControl_BackColor;      // OLE_COLOR
extern int32_t vb6_UserControl_BackStyle;      // Fix 255: 0=Transparent 1=Opaque (与 BackColor 同族)
extern int32_t vb6_UserControl_ForeColor;      // OLE_COLOR
// 账 #305 第四百二刀 (仿 Fix 255 BackStyle 族): UserControl.BorderStyle / FillColor。McListBox
// Hybrid 的 .ctl 用 `UserControl.BorderStyle = …` 与 `UserControl.FillColor = …` (并读回 FillColor)。
// 与 BackColor/BackStyle 同档: 可读写 int32_t 宿主状态槽 (BorderStyle 0=None/1 单线; FillColor OLE_COLOR)。
extern int32_t vb6_UserControl_BorderStyle;    // 0=None 1=单线 (UC 宿主边框)
extern int32_t vb6_UserControl_FillColor;      // OLE_COLOR (UC 填充色, self-subclasser/paint 读回)
extern int16_t vb6_UserControl_RightToLeft;    // TriState: 0/1/-1
extern void*   vb6_UserControl_ParentControls; // Controls 集合 (For Each)
extern void*   vb6_UserControl_Controls;       // Fix <vbeclipse>: UserControl.Controls (未建模, NULL)
// Fix 109: Font 是**对象指针** (生成代码把它作为 vb6_ComIface_Font* 实参传递,
// 同时对它做 `.成员` 访问 —— 成员访问由生成端改写为 '->', 见 CodeEmitter::emitLine).
extern vb6_ComIface_Font* vb6_UserControl_Font;
struct vb6_UserControl_Ambient_Type { vb6_ComIface_Font* Font; };
extern struct vb6_UserControl_Ambient_Type vb6_UserControl_Ambient;

void vb6_UserControl_Refresh(void);
// `UserControl.PaintPicture pic, dx, dy, dw, dh, sx, sy, sw, sh, [opcode]`
// 坐标单位为 UserControl.ScaleMode (默认缇); 画到当前 UserControl.hDC。
void vb6_UserControl_PaintPicture(void* picture, float destX, float destY,
                                  float destW, float destH, float srcX,
                                  float srcY, float srcW, float srcH, ...);
// Fix <vbeclipse>: `UserControl.Line (x1,y1)-(x2,y2), [color], [mode]`
// (ucTab.ctl:231-241). 生成端把 `-` 连写的坐标对拍平为 5 个固定实参, 末参
// `, B` / `, BF` 模式常量按 Fix 102 口径原样追加 → 需变参承接 (5 参与 6 参
// 两种形态在源码里都存在). 定义见 vb6rtl_com.c (no-op, 重绘路径负责最终成像).
void vb6_UserControl_Line(double x1, double y1, double x2, double y2, int32_t color, ...);
// Fix 110z: UserControl.Size width, height — 设置控件尺寸 (单位同 ScaleMode).
// Charts 2020 LabelPlus.ctl:1371 `UserControl.Size (lWidth + 1) * ..., ...`
// 生成 vb6_UserControl_Size(w, h), 此前无声明 → C2065/C2064.
void vb6_UserControl_Size(double width, double height);
void vb6_UserControl_CancelAsyncRead(BSTR propName);
// 账 #305 第49刀 (VBWebView2): `UserControl.Print sLabel` → vb6_UserControl_Print(BSTR)。
// 无图形宿主 no-op, 定义见 vb6rtl_com.c。此前无声明 → C4013 + LNK2019。
void vb6_UserControl_Print(BSTR text);
int32_t vb6_UserControl_TextWidth(BSTR text);
int32_t vb6_UserControl_TextHeight(BSTR text);

// Fix 111: UserControl 的其余内建方法 (.ctl 里常以裸名书写,
// 生成 C 端由 cgen 的宿主伪对象成员表映射为 vb6_UserControl_<Member>).
//   ScaleX/ScaleY(x, fromScale, toScale) → 单位换算
//   AsyncRead(url, asyncType, propertyName, flags) → 异步读取 (编译形态下空操作)
//   PropertyChanged(propName) → 通知容器属性已变 (触发容器端的 Changed/属性刷新)
// Fix 224: VB6 的 ScaleX/ScaleY 接受 **Variant 实参** —— VB6 在这里做的是隐式数值转换,
// 而 UDT/集合链上的**后期绑定属性读**交回的是 vb6_VARIANT **值**:
//   vb6_UserControl_ScaleX(vb6_VariantFromComResult(vb6_ComGetProp(…, L"Width")), 10, 3)
// → C2440 "无法从 vb6_VARIANT 转换为 double" (ComCtlsDemo CoolBar.c:1239/1240/1241/1242
//   等 ×86, 场景 `ScaleX(Me.Bands(i).Item(i).Width, vbTwips, vbPixels)`)。
// 宿形参是 `double`, 上面那一对早前直接把这个 VARIANT 值塞进去 ⇒ 编不过。
//
// 修法与 vb6rtl_variant.h 的 `vb6_VariantFromValue` **同一口径**: 真函数改挂 `_Raw` 后缀,
// 原名交 `_Generic` 宏按**首参类型**分派 —— C 标量走原函数 (既有全部调用点行为一字不变),
// vb6_VARIANT 走 `…V` 档先用 vb6_VariantToDouble 取回数值再换算。
// 这样一处 RTL 改动就把"VB6 隐式 Variant→数值"这一格补齐, 不必去动散布在多条调用发射
// 路径上的 codegen (那条路风险大且 Charts 等工程会跟着漂)。
double vb6_UserControl_ScaleXRaw(double x, int32_t fromScale, int32_t toScale);
double vb6_UserControl_ScaleYRaw(double y, int32_t fromScale, int32_t toScale);

// Variant 档: 先 vb6_VariantToDouble 把 VARIANT 解成 double, 再走同一份换算实现。
static __inline double vb6_UserControl_ScaleXV(vb6_VARIANT x, int32_t fromScale,
                                               int32_t toScale) {
    return vb6_UserControl_ScaleXRaw(vb6_VariantToDouble(x), fromScale, toScale);
}
static __inline double vb6_UserControl_ScaleYV(vb6_VARIANT y, int32_t fromScale,
                                               int32_t toScale) {
    return vb6_UserControl_ScaleYRaw(vb6_VariantToDouble(y), fromScale, toScale);
}

#define vb6_UserControl_ScaleX(x, fromScale, toScale) _Generic((x), \
    vb6_VARIANT: vb6_UserControl_ScaleXV,  \
    default:     vb6_UserControl_ScaleXRaw)((x), (fromScale), (toScale))
#define vb6_UserControl_ScaleY(y, fromScale, toScale) _Generic((y), \
    vb6_VARIANT: vb6_UserControl_ScaleYV,  \
    default:     vb6_UserControl_ScaleYRaw)((y), (fromScale), (toScale))

// 账 #196 第三条: 上面那一对只是**转手**到这里 —— 单位换算的实现只有一份，名字不带宿主前缀，
// 因为 PictureBox / 窗体 / `Me.` / With 块里那一枚控件 / 窗体模块里裸写 这四形接收者要的是同一件事。
// 声明留在本头是因为换算的声明本来就住在这儿，而生成 C 只 include vb6rtl.h (本头由它带进来)。
double vb6_ScaleUnitX(double x, int32_t fromScale, int32_t toScale);
double vb6_ScaleUnitY(double y, int32_t fromScale, int32_t toScale);
void   vb6_UserControl_AsyncRead(BSTR url, int32_t asyncType, BSTR propertyName,
                                 int32_t flags);
void   vb6_UserControl_PropertyChanged(BSTR propName);
/* 账 #305 第二百八十五刀: 容器侧的那一位主人 —— `UserControl.PropertyChanged <名>` 交进来,
   只有 `Value` 这一发、且**这一枚自己现在答真**时才去撤同容器同型的单选兄弟。
   声明在本头是因为发方 (vb6rtl_com.c 的薄壳) 与实现 (uc_host.c) 不同 TU、而两头都 include 本头。 */
void   vb6_UC_ValueGroupNotify(const wchar_t* propName);

// Fix 133u: czUI.ctl 用到的其余 UserControl 宿主成员.
//   UserControl.hWnd    → extern void*  (控件自身窗口句柄, push 时填充)
//   UserControl.AutoRedraw → extern int16_t (重绘模式; czUI 仅判断)
//   UserControl.Cls()   → 清空控件客户区背景 (下轮 WM_PAINT 重绘)
extern void*   vb6_UserControl_hWnd;
extern int16_t vb6_UserControl_AutoRedraw;
void   vb6_UserControl_Cls(void);

// Fix 133u: UserControl.Parent (容器窗体对象). czUI.ctl 用它做全屏/恢复窗体:
//   UserControl.Parent.hWnd       → vb6_UC_ParentHwnd(void)
//   UserControl.Parent.Icon.Handle→ vb6_UC_ParentIconHandle(void)
//   UserControl.Parent.Move l,t,w,h → vb6_UC_ParentMove(l,t,w,h) —— 四档是 **VB 侧量纲**
//                                   (窗体容器=缇)，账 #251 起内部转调 vb6_ControlMove，
//                                   不在这里自己拼 MoveWindow
//   With UserControl.Parent       → vb6_UC_ParentObject(void) (返回窗体 HWND,
//                                   With 内 .Left/.Top/.Width/.Height 走宿主模型的属性
//                                   分派, 两头都问 vb6forms_ctrl.c 那四对进出口)
// 由 cgen 生成端文本重写 (CodeEmitter::emitLine, Fix 133u) 把生成 C 里的
// "vb6_UserControl_Parent.<成员>" 链改写为这些函数 — 见 cgen_base.cpp.
void*   vb6_UC_ParentObject(void);
void*   vb6_UC_ParentHwnd(void);
void*   vb6_UC_ParentIconHandle(void);
void    vb6_UC_ParentMove(int32_t left, int32_t top, int32_t width, int32_t height);

// --- Ambient 宿主环境 ---
extern vb6_ComIface_Font* vb6_Ambient_Font;  // 容器默认 Font
extern int16_t vb6_Ambient_UserMode;         // -1=运行期 0=设计期
extern BSTR    vb6_Ambient_DisplayName;      // 控件实例名
extern int32_t vb6_Ambient_ForeColor;
extern int32_t vb6_Ambient_BackColor;
extern int16_t vb6_Ambient_RightToLeft;   // Fix 154-B: TriState 从环境属性
// VBRUN AmbientProperties remaining 9 members (msvbvm60.dll TYPELIB resource #3).
extern int32_t vb6_Ambient_LocaleID;
extern int16_t vb6_Ambient_MessageReflect;
extern BSTR    vb6_Ambient_ScaleUnits;
extern int16_t vb6_Ambient_TextAlign;
extern int16_t vb6_Ambient_UIDead;
extern int16_t vb6_Ambient_ShowGrabHandles;
extern int16_t vb6_Ambient_ShowHatching;
extern int16_t vb6_Ambient_SupportsMnemonics;
extern void*   vb6_Ambient_Palette;

// Fix 214: ComCtlsDemo (ComCtls 控件组) 用到的其余宿主伪对象成员。
// 生成端 M22 host-pseudo-object 通路按 `vb6_<伪对象>_<成员>` 拼名, 而这些名字此前
// 既不在本头也不在任何 RTL 源里 → C2065 (111 个 TU 里实测: vb6_UserControl_Appearance
// 22 处 / _AccessKeys 18 / _DrawStyle 10 / vb6_Ambient_DisplayAsDefault 4 /
// vb6_Extender_Default 4 / vb6_Extender_Cancel 4)。
// 与 Fix 154-B / 174 同一档次: Standard EXE 编译形态下容器不活动, 但这些槽位**不是**
// 只写的样板 —— 控件自己的属性过程会把它们读回来 (CheckBoxW.FrameW 的 Appearance
// getter 直接返回它并据此挑 ForeColor; LabelW/LinkLabel/CommandLink 用 DrawStyle 决定
// 画不画边; FrameW 把 Caption 里的加速键写进 AccessKeys), 所以必须是可读写的真实槽位,
// 不能退化成"恒零的桩"。
// 类型按生成代码的实际用法定 (逐个核过, 别照 VB6 声明表猜):
//   Appearance 在 prop_get_Appearance 里是 int32_t (返回类型就是 int32_t);
//   DrawStyle 与 vbSolid/vbInvisible 直接比较赋値 → int32_t;
//   AccessKeys 被 vb6_ChrW / vb6_BSTR_Empty 赋値 → BSTR;
//   Ambient.DisplayAsDefault 与 Extender.Default/Cancel 是 Boolean → int16_t。
extern int32_t vb6_UserControl_Appearance;   // 0=Flat 1=3D
extern int32_t vb6_UserControl_DrawStyle;    // DrawStyle: vbSolid=0 / vbInvisible=5
extern BSTR    vb6_UserControl_AccessKeys;   // 加速键字符 (Caption 里 & 后的那一个)
// Fix 221: ComCtlsDemo 的两个 UserControl 成员 —— 生成端按
// `vb6_<伪对象>_<成员>` 拼名, 而这两个名字此前既不在本头也不在任何 RTL 源里 ⇒
// C2065 (实测 9 处 vb6_UserControl_EventsFrozen: DTPicker/MonthView/VirtualCombo/
// VListBox; 3 处 vb6_UserControl_ContainedControls: FrameW ×2 / StatusBar)。
//
//   EventsFrozen —— `.ctl` 里只出现在**读**位置
//     (`If Length > 0 And UserControl.EventsFrozen = False Then` 这一族)。
//     VB6 语义: 设计器在批量设属性时冻结事件; Standard EXE 运行期恒 False。
//     全工程没有任何一处写它 ⇒ 一枚恒 0 的 int16_t 就是正确值, 不是桩。
//   ContainedControls —— `Set ContainedControls = UserControl.ContainedControls`
//     与 `For Each ControlEnum In UserControl.ContainedControls` 两种用法, 都是
//     **按值取集合**. 它不是宿主前缀命名契约那一族: RTL 侧的真实实体是控件集合
//     单例 (uc_controls.c 的 vb6_UC_Controls()), 由 uc_controls.c 初始化这里这枚
//     extern, 使它与 `Controls` 裸名那条路 (cgen_expr_ident_builtin.inc 发
//     vb6_UC_Controls()) 落到**同一个**对象 —— 否则 `For Each` 枚举到空集。
extern int16_t vb6_UserControl_EventsFrozen;
extern void*   vb6_UserControl_ContainedControls;
extern int16_t vb6_Ambient_DisplayAsDefault; // Ambient: 容器是否把本控件当默认按钮
// Extender: CommandButton.Default / .Cancel 转发。注意拼写 —— `Default` 是 VB6 关键字,
// 发码端 cIdent 给关键字加 `vb6_` 前缀, 所以 C 名是 vb6_Extender_**vb6_**Default
// (不是 vb6_Extender_Default)。`Cancel` 不是关键字, 照常。
extern int16_t vb6_Extender_vb6_Default;
extern int16_t vb6_Extender_Cancel;

// --- Extender (容器提供的扩展对象) ---
extern int32_t vb6_Extender_Left;
extern int32_t vb6_Extender_Top;
// Fix 153-B: UserControl 的 Extender 属性转发样板 (VB6 .ctl 里
//   `X = Extender.X` / `Extender.X = Value` 形式). 设计期对象, 运行期
// (Standard EXE) 恒不活动, 故只需类型正确的可读写全局槽位. 命名与
// cgen 的 host-pseudo-object M22 发射一致 (`Extender.Tag` → vb6_Extender_Tag).
extern int32_t vb6_Extender_Width;
extern int32_t vb6_Extender_Height;
// Fix 162: cgen 对宿主伪对象按 `<对象名>_<成员>` 发射, 故 `UserControl.Width` 与
// `Extender.Width` 是两个不同的标识符, 而 VB6 里是同一个值 (控件外框, 容器缇)。
// 两者由 vb6_uc_push 一起同步。
extern int32_t vb6_UserControl_Width;
// 写侧: `UserControl.Width/Height = v` 是**实例属性**写, 必须落到窗口上
// (只写全局量的话 AutoSize 算对了也不动窗口, 控件永远停在设计期尺寸)。
void vb6_UserControl_SetWidth(int32_t twips);
void vb6_UserControl_SetHeight(int32_t twips);
extern int32_t vb6_UserControl_Height;
extern int16_t vb6_Extender_Visible;
extern BSTR    vb6_Extender_Tag;
extern BSTR    vb6_Extender_ToolTipText;
extern int32_t vb6_Extender_DragMode;
extern int32_t vb6_Extender_Align;
extern int32_t vb6_Extender_HelpContextID;
extern int32_t vb6_Extender_WhatsThisHelpID;
extern void*   vb6_Extender_Container;   // Set 对象 (Form/UserControl)
extern void*   vb6_Extender_DragIcon;    // Set 对象 (Picture)

// Fix 174: Extender / UserControl 宿主方法 (VBFlexGrid.ctl 引用:
//   UserControl.OLEDrag / Extender.Drag / Extender.SetFocus / Extender.ZOrder).
// Standard EXE 编译形态下容器不活动, 方法为最小可行实现 (见 vb6rtl_com.c).
void vb6_UserControl_OLEDrag(void);
void vb6_Extender_Drag(vb6_VARIANT* Action, int _has_Action);
void vb6_Extender_SetFocus(void);
void vb6_UserControl_SetFocus(void);
void vb6_Extender_ZOrder(vb6_VARIANT* Position, int _has_Position);
// ucSegmentedControl.ctl `Public Function Move(Left As Single, Optional Top, Optional Width,
// Optional Height)` 体内按可选参数个数分四档调用 `Extender.Move ...`。生成侧形参形状为
// (float* Left, vb6_VARIANT* Top, vb6_VARIANT* Width, vb6_VARIANT* Height, 三个 _has_N)。
// 单位是 twips (ScaleMode=3)，实现把它换算成像素后 SetWindowPos 到宿主窗口。
void vb6_Extender_Move(float* Left, vb6_VARIANT* Top, vb6_VARIANT* Width, vb6_VARIANT* Height,
                       int _has_Top, int _has_Width, int _has_Height);

// Fix 133u: czUI.ctl 用到 Extender 的 Visible / Height
//   (UserControl.Extender.Visible 赋值 + 判断, .Height 读取).
//   生成 C 是结构体字段访问 `vb6_UserControl_Extender.Visible`, 故提供该结构体.
//   注意: 不能命名为 extern 单独变量, 因为 cgen 会把 Extender 当作对象,
//   `.Visible` 作为字段追加. 结构体字段与生成代码天然吻合.
// Fix 221: DataChanged 也走这条形状 —— `UserControl.Extender.DataChanged = True`
//   (ComCtlsDemo 里 32 处, CheckBoxW/ComboBoxW/DTPicker/ImageCombo/LabelW/ListBoxW/
//   MonthView/ProgressBar/RichTextBox/Slider … 全是在"属性页改了值"之后通知容器
//   刷新). 它**只能**是结构体字段: 同一个 `.ctl` 里 `Extender.DataChanged` 那类
//   裸对象写法另有 vb6_Extender_* 全局那一族, 而 `UserControl.Extender.X` 拼出来
//   的对象名是 vb6_UserControl_Extender, 后面跟的成员由这里决定。
struct vb6_UserControl_Extender_Type {
    int16_t Visible;      // -1=可见 0=隐藏 (czUI 置位保存; 实际由宿主/property 配合)
    int32_t Height;       // 容器提供的控件外接高度 (twips/pixels 随 ScaleMode)
    int16_t DataChanged;  // Fix 221: 容器是否要重读控件的绑定数据 (运行期恒不活动)
    // ucSegmentedControl.ctl: `UserControl.Extender.ToolTipText = ...` 直接落在这枚
    // 结构体的字段上 (SetExtenderMember 那张表只覆盖 Tag/Visible/... 不含它)。
    BSTR ToolTipText;
    // ucTreeView: ucScrollbar.ctl 的 Property Get/Set Parent/Top/Left/Name 直接读写
    // `UserControl.Extender.<成员>`. 这些值本来就是**每实例一份**的设计期位置,
    // push 时从 vb6_UCRec 灌进来 (见 uc_host.c), pop 由 vb6_UCSaved.ext 快照还原。
    void*   Parent;       // Extender.Parent = 容器对象 (此处即容器窗体 HWND)
    int32_t Top;          // 设计期 Top (twips)
    int32_t Left;         // 设计期 Left (twips)
    BSTR    Name;         // 控件实例名 (Ambient.DisplayName 同一份缓存)
    // `UserControl.Extender.ZOrder v` 生成成员函数调用形态 (2 实参: 值 + has 标记)。
    void  (*ZOrder)(int32_t* value, int32_t hasValue);
    // §56: `UserControl.Extender.Index` —— pdButtonStrip.ctl / pdLabel.ctl 在
    // `VBHacks.InControlArray(...)` 之后读它来区分数组里的哪一枚。push 时从
    // 当前实例记录 r->index 灌入 (-1 = 非控件数组)。
    int32_t Index;
};
extern struct vb6_UserControl_Extender_Type vb6_UserControl_Extender;
/* Fix 294 / 3a: Extender.<成员> = v 的实例感知写入口(代码生成侧调用)。
   内部按当前记录落进 b6_UCRec.ext*; 没有当前记录时退回全局, 与
   b6_UC_ExtenderField 的兜底一致。kind 约定 0=BSTR / 2=int16 / 3=int32。 */
void* vb6_UC_GetExtenderMemberObj(const wchar_t* name);
void vb6_UC_SetExtenderMember(const wchar_t* name, void* value);
/* 账 #305 第二百九十二刀: `UserControl.AutoRedraw = v` 的代码生成侧入口 —— 建/拆
   常驻离屏表面 (VB6 里 AutoRedraw=True 之后 UserControl.hDC 就是那张位图)。 */
void vb6_UC_SetAutoRedraw(void* value);
/* 账 <font-color>: `UserControl.ForeColor = v` 的代码生成侧入口 —— 写全局 + 立刻
   设当前 paint DC 的文本色 (VB6 的 UserControl.hDC 吃这个色)。 */
 void vb6_UC_SetForeColor(int32_t ole);
 /* 账 #305 第四百廿九刀: `UserControl.FillColor = v` 落 DC brush (McListBox 选中项铺 SelColor)。 */
 void vb6_UC_SetFillColor(int32_t ole);
/* 缺陷 1: `UserControl.MousePointer = v` 的代码生成侧入口 —— 存进本实例记录并
   把光标应用到宿主窗口 (vbNoDrop => IDC_NO 等系统光标)。 */
void vb6_UC_SetMousePointer(int32_t pointer);
/* ucTreeView: `UserControl.FontBold` / `UserControl.FontUnderline` 的持久值。
   见 vb6rtl_com.c 定义; push/pop 按实例存取, 绘制/TextWidth 时叠加到
   vb6_UserControl_Font 之上 (VB6 里这两个属性就是 Font 对象的 Bold/Underline)。 */
extern int16_t vb6_UserControl_FontBold;
extern int16_t vb6_UserControl_FontUnderline;
/* b975 (AnimatedChart): UserControl.FontName / UserControl.FontSize (StdFont 快捷属性) 的读槽。
   定义见 vb6rtl_com.c; 写侧 vb6_UC_SetFontName / vb6_UC_SetFontSize 会把两格与 Font 对象同步。 */
extern float vb6_UserControl_FontSize;
extern BSTR  vb6_UserControl_FontName;
void vb6_UC_SetFontSize(double size);
void vb6_UC_SetFontName(const wchar_t* name);
/* `Set UserControl.Font = v` / `UserControl.FontBold = v` 的代码生成侧入口:
   写全局并立刻把派生 HFONT 选进当前 paint DC (VB6 的 hDC 立即吃新字体)。 */
 void vb6_UC_SetFont(void* font);
 void vb6_UC_SetFontFlag(int32_t which, int32_t value);   /* which: 0=Bold 1=Underline */
 /* 账 #305 第四百廿七刀: `UserControl.BackColor = v` 落 host 窗口 (修列表底色灰)。 */
 void vb6_UC_SetHostBackColor(int32_t color);
void vb6_UC_SetHostBorderStyle(int32_t borderStyle);
/* `UserControl.Extender.ZOrder v` 的实现 (HWND_TOP / HWND_BOTTOM)。 */
void vb6_UC_ExtenderZOrder(int32_t* value, int32_t hasValue);
/* 同上: 窗体第一帧之前把 TabStrip 宿主沉到父窗口最底 (VB6 实测 z 序)。 */
void vb6_UC_SinkTabBackdrops(void* parentHwnd);
void vb6_UC_SetControlContainer(void* hwnd);
int32_t vb6_UC_GetExtenderMemberNum(const wchar_t* name);
BSTR    vb6_UC_GetExtenderMemberStr(const wchar_t* name);

// --- PropertyPage 设计器页 ---
extern void*   vb6_PropertyPage_hwnd;
extern void*   vb6_PropertyPage_hWnd;        // 生成代码两种拼写并存
extern int32_t vb6_PropertyPage_ScaleMode;
extern int32_t vb6_PropertyPage_ScaleHeight;
extern int16_t vb6_PropertyPage_Changed;     // PropertyPage 内建 Changed 属性
                                               // (生成 C 直接引用裸名 Changed)
static inline void vb6_PropertyPage_Refresh(void) { vb6_UserControl_Refresh(); }

// Fix 153: PropertyPage.SelectedControls(index) — 设计期属性页取"当前被编辑控件"
// 集合中的第 index 个 Control. 在 Standard EXE 运行期属性页永不加载, 该集合恒空,
// 故返回 NULL (void*) 即可. cgen 会把 `SelectedControls(0).<Prop>` 的成员访问按
// 后期绑定 COM 生成 (vb6_ComGetProp/SetProp), 而 RTL 对 NULL IDispatch* 是安全空
// 操作 (取回空 VARIANT / 写为 no-op), 与本文件其余 PropertyPage 内建同源.
// 定义为 static inline: 保证任意引用它的生成 TU 都拿到实体, 无需登记链接单元.
static inline void* vb6_PropertyPage_SelectedControls(int32_t index) {
    (void)index;
    return (void*)0;
}

// --- HitTest 常量 (VB6 HitResult) ---

// PropertyPage 的 Changed 只有 vb6_PropertyPage_Changed 这一个名字 (账 #219)。
// 这里曾 extern 过一枚裸名 `int16_t Changed` 给"源码里裸写 Changed"落脚 —— 注释当时说
// "项目自定义的 Changed 只会以类字段或模块限定名出现, 不会占用裸键"，**这句是错的**:
// 标准模块里 `Public Changed As Long` 在生成的模块 C 里就是裸名 (探针实测 C2371 / no exe)。

// --- AsyncProperty / Picture 类型常量 (VB6 内建, 此前缺失) ---

// Picture.Line 的 B / BF 由 parser 在 style 位置折成字面量 1/2 (账 #220) —— 这里曾
// extern 过两枚裸名 C 全局，与 VB 工程里叫 B 的模块级变量直接撞车，故删除。

#ifdef __cplusplus
}
#endif
