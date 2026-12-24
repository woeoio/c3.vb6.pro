#pragma once
// vb6forms_prop_form.h - 窗体属性 (P20-40)、Label (P20-39)、Menu (P20-36)、按钮 Style (P20-38)、Shape/Line (P20-34/35)、PictureBox 图形属性 (P20-42)
// 由 vb6forms.h 伞头按固定顺序 include，不要单独使用
// 内容 = 拆分前 vb6forms.h 第 379~449 行，逐行未改

#include <stdint.h>

#ifdef __cplusplus
extern "C" {
#endif

// Form属性 (P20-40)
int32_t vb6_GetKeyPreview(void* hwnd);
void vb6_SetKeyPreview(void* hwnd, int32_t val);
int32_t vb6_GetWindowState(void* hwnd);
void vb6_SetWindowState(void* hwnd, int32_t val);
/* 账 (MDI 布局刀): 设计期 WindowState (0/1/2) 的登记口 —— 创建时记下, 由
 * vb6_ShowForm 在窗体上屏之后落地。MDI 子窗的 `c.Show` 走晚绑定, 经宿主模型
 * 直接调 vb6_ShowForm, **绕过** cgen 的 `vb6_form_show_X` (夹具 mdimax 实测:
 * 生成代码里那句 vb6_SetWindowState 根本没执行)。 */
void vb6_SetDesignWindowState(void* hwnd, int32_t val);
void vb6_ApplyDesignWindowState(void* hwnd);
// 账 (b734 第三十三刀): 出口型别 int32_t → **float** —— VB6 里 ScaleWidth / ScaleHeight
// 是 Single (同族的 ScaleLeft / ScaleTop 也是)。这一改让**强类型**那一路装进 Variant 时
// 也答 Single (vb6_VariantFromValue 按 C 类型分派) ⇒ 强类型 / 晚绑定两路同型。
float vb6_GetScaleWidth(void* hwnd);
float vb6_GetScaleHeight(void* hwnd);
// 账 #305 第四/第五格: 与 ScaleWidth/ScaleHeight 同一套自定义坐标系的另外两个数。
// 读法同样问 vb6_UserScaleOf (见 vb6forms_widget.c), 没挂坐标系时恒 0 (VB6 语义)。
// 账 (b735 第三十四刀): 出口型别 int32_t → **float** —— VB6 里 ScaleLeft / ScaleTop 也是
// Single (b734 已把同族的 ScaleWidth / ScaleHeight 翻成 float)。这一改让**强类型**那一路
// 装进 Variant 时也答 Single (vb6_VariantFromValue 按 C 类型分派) ⇒ 强类型 / 晚绑定两路同型。
float vb6_GetScaleLeft(void* hwnd);
float vb6_GetScaleTop(void* hwnd);
/* 账 (b741 第四十刀): Scale 四枚属性的**写侧**。真 VB6 6.00.9782 一手分档实测
 * (b740 / VB6_SCALE_PROBE §十一): ScaleLeft / ScaleTop / ScaleWidth / ScaleHeight 在
 * 默认 / Twips / vbUser / Scale 之后再写 四种前置下**全是 read/write、保留小数、互独立**
 * ⇒ b733 那条「运行时只读」的前提**已被推翻**。setter 语义: 读当前**有效四元**(走与读侧
 * 同一条 vb6_UserScaleOf 权威, 未挂坐标系时按派生值) → 改其中一格 → vb6_SetUserScale 存回
 * (置 VB6_UserScaleSet)。绝不伪造 —— 接错比没接更糟 (b733 的告诫仍立)。 */
void vb6_SetScaleLeft(void* hwnd, float v);
void vb6_SetScaleTop(void* hwnd, float v);
void vb6_SetScaleWidth(void* hwnd, float v);
void vb6_SetScaleHeight(void* hwnd, float v);
int32_t vb6_GetControlBox(void* hwnd);
void vb6_SetControlBox(void* hwnd, int32_t val);
int32_t vb6_GetMaxButton(void* hwnd);
void vb6_SetMaxButton(void* hwnd, int32_t val);
int32_t vb6_GetMinButton(void* hwnd);
void vb6_SetMinButton(void* hwnd, int32_t val);
// Label属性 (P20-39)
int32_t vb6_GetLabelAutoSize(void* hwnd);
void vb6_SetLabelAutoSize(void* hwnd, int32_t val);
int32_t vb6_GetLabelWordWrap(void* hwnd);
void vb6_SetLabelWordWrap(void* hwnd, int32_t val);
int32_t vb6_GetLabelBackStyle(void* hwnd);
void vb6_SetLabelBackStyle(void* hwnd, int32_t val);
// Menu属性 (P20-36)
int32_t vb6_MenuResolveCommandId(void* menuHandle, int32_t menuId);
int32_t vb6_MenuDynamicIndex(void* menuHandle, int32_t baseId, int32_t actualId);
void vb6_MenuRegisterAlias(void* menuHandle, int32_t logicalId, int32_t actualId);
void* vb6_GetMenuCaption(void* menuHandle, int menuId);
void vb6_SetMenuCaption(void* menuHandle, int menuId, void* bstrCaption);
int32_t vb6_GetMenuChecked(void* menuHandle, int menuId);
void vb6_SetMenuChecked(void* menuHandle, int menuId, int32_t val);
int32_t vb6_GetMenuEnabled(void* menuHandle, int menuId);
void vb6_SetMenuEnabled(void* menuHandle, int menuId, int32_t val);
int32_t vb6_GetMenuVisible(void* menuHandle, int menuId);
void vb6_SetMenuVisible(void* menuHandle, int menuId, int32_t val);
// 账 §11.291: 菜单弹出（VB 的 `PopupMenu X, [flags], [X], [Y], [bold]` 语句）。
// 返回用户点中的命令 ID（0 = 没选），调用方按 ID 派发到 `vb6_<模块>_<菜单项>_Click`。
// x < 0 / y < 0 表示“用当前鼠标位置”（VB6 缺省口径）。
// `ownerHwnd` 是给 TrackPopupMenu 的宿主窗口（窗体 HWND 或 UserControl 的 HWND）。
int32_t vb6_MenuTrackPopup(void* hMenu, void* ownerHwnd, int32_t x, int32_t y);
// 可见性为 False 的顶层弹出菜单不挂到菜单栏 (VB6 不显示), 但仍要能作为
// PopupMenu 参数弹出; 用 (ownerHwnd, 顶层菜单槽位) 注册/查找其 HMENU。
void vb6_MenuRegisterPopup(void* ownerHwnd, int32_t pos, void* hPopup);
void* vb6_MenuLookupPopup(void* menuBar, void* ownerHwnd, int32_t pos);
/* 账 #305 第68刀: 顶层/子弹出菜单展开前 (WM_INITMENUPOPUP) 触发 VB6 menu*_Click 动态建项 */
void vb6_MenuRegisterInitCallback(void* ownerHwnd, void* hPopup, void* fn);
void vb6_MenuDispatchInit(void* ownerHwnd, void* hPopup);
/* 账 #b851: 跨窗体 `FormX.PopupMenu FormX.Menu` —— proxyToken 来自 vb6_form_ctrl_<F>_<M>() */
void vb6_MenuTrackPopupProxy(void* proxyToken, void* ownerHwnd);
// 按钮Style属性 (P20-38)
int32_t vb6_GetButtonStyle(void* hwnd);
void vb6_SetButtonStyle(void* hwnd, int32_t val);
// Shape属性 (P20-34)
int32_t vb6_GetShapeType(void* hwnd);
void vb6_SetShapeType(void* hwnd, int32_t val);
int32_t vb6_GetShapeBorderWidth(void* hwnd);
void vb6_SetShapeBorderWidth(void* hwnd, int32_t val);
int32_t vb6_GetShapeBorderStyle(void* hwnd);
void vb6_SetShapeBorderStyle(void* hwnd, int32_t val);
int32_t vb6_GetShapeFillStyle(void* hwnd);
void vb6_SetShapeFillStyle(void* hwnd, int32_t val);
int32_t vb6_GetShapeBorderColor(void* hwnd);
void vb6_SetShapeBorderColor(void* hwnd, int32_t val);
int32_t vb6_GetShapeFillColor(void* hwnd);
void vb6_SetShapeFillColor(void* hwnd, int32_t val);
// Shape/Line窗口类注册 (P20-35)
void vb6_RegisterShapeLineClasses(void* hInstance);
// Line属性 (P20-35)
int32_t vb6_GetLineX1(void* hwnd);
void vb6_SetLineX1(void* hwnd, int32_t val);
int32_t vb6_GetLineY1(void* hwnd);
void vb6_SetLineY1(void* hwnd, int32_t val);
int32_t vb6_GetLineX2(void* hwnd);
void vb6_SetLineX2(void* hwnd, int32_t val);
int32_t vb6_GetLineY2(void* hwnd);
void vb6_SetLineY2(void* hwnd, int32_t val);
int32_t vb6_GetLineBorderWidth(void* hwnd);
void vb6_SetLineBorderWidth(void* hwnd, int32_t val);
int32_t vb6_GetLineBorderStyle(void* hwnd);
void vb6_SetLineBorderStyle(void* hwnd, int32_t val);
int32_t vb6_GetLineColor(void* hwnd);
void vb6_SetLineColor(void* hwnd, int32_t val);
// PictureBox图形属性 (P20-42)
int32_t vb6_GetAutoRedraw(void* hwnd);
void vb6_SetAutoRedraw(void* hwnd, int32_t val);
void vb6_AutoRedrawRefit(void* hwnd);
int32_t vb6_GetScaleMode(void* hwnd);
void vb6_SetScaleMode(void* hwnd, int32_t val);
// 自定义坐标系 (VB6 的 vbUser): 由 `Scale (x1,y1)-(x2,y2)` 设, 存的就是 VB6 那四个
// Single 属性 —— ScaleLeft / ScaleTop / ScaleWidth / ScaleHeight。
// vb6_UserScaleOf 返回 1 = 这枚窗口今天挂着一套自定义坐标系 (0 = 走那六档固定单位)。
void vb6_SetUserScale(void* hwnd, double left, double top, double width, double height);
int32_t vb6_UserScaleOf(void* hwnd, double* left, double* top, double* width, double* height);
void vb6_ClearUserScale(void* hwnd);
// 账 #196: 控件的 `.hDC` —— 见 vb6forms_ctrl.c 那条注释：两档来源（_Paint 派发期用外层
// 挂上的 VB6_PaintDC，否则窗口 DC），且**一个对象一张**，反复读回同一个句柄，销毁时归还。
intptr_t vb6_GetControlHDC(void* hwnd);
// 账 #196: 按 HWND 的文字量（TextHeight / TextWidth）。量这枚控件自己的字体、交这枚控件
// 自己的 ScaleMode 单位 —— 见 vb6forms_ctrl.c 那一段（DC 与 Print 同一处权威）。
float vb6_ControlTextWidth(void* hwnd, void* bstrText);
float vb6_ControlTextHeight(void* hwnd, void* bstrText);
float vb6_GetCurrentX(void* hwnd);
void vb6_SetCurrentX(void* hwnd, float val);
float vb6_GetCurrentY(void* hwnd);
void vb6_SetCurrentY(void* hwnd, float val);

#ifdef __cplusplus
}
#endif
