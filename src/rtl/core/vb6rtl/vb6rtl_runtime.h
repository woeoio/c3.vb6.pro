#pragma once
// vb6rtl_runtime.h - 运行时初始化/退出、ParamArray 支持、Option Compare、运行期补充
// 必须排在 array / builtin 之后（依赖 SafeArray 与 DebugPrintStr 声明）
#include "vb6rtl_base.h"

#ifdef __cplusplus
extern "C" {
#endif

// ============================================================
// 运行时初始化/退出
// ============================================================

/* C30-9: 启动窗体销毁时的「请求退出」（生成码 cgen_form_wndproc_dispatch.inc 的
 * Fix 144 支调它代替旧的 PostQuitMessage）。与 WM_QUIT 的区别只有一条：**可以撤销** ——
 * 同一事件里紧跟着 `Main.Show` 会走 vb6_Forms_Register() 把它清掉，泵顶每轮重问
 * vb6_Forms_QuitPending()（实现见 vb6rtl_system.c）。 */
void vb6_Forms_RequestQuit(void);

// ============================================================
// ParamArray runtime support (P14.1.5)
// ============================================================

SAFEARRAY* vb6_PA_Create(int32_t count);
void vb6_PA_Destroy(SAFEARRAY* psa);
void vb6_PA_SetVariant(SAFEARRAY* psa, int32_t index, VARIANT* pv);
/* ParamArray 转发: 把整个数组当 VT_ARRAY|VT_VARIANT 元素递出去 (VB6 语义),
   而不是 PA_SetLong 把 SAFEARRAY* 截成 VT_I4 (接收端 UBound 得 NULL → 错误 9)。 */
void vb6_PA_SetSafeArray(SAFEARRAY* psa, int32_t index, SAFEARRAY* src);
void vb6_PA_SetLong(SAFEARRAY* psa, int32_t index, int32_t val);
void vb6_PA_SetLongPtr(SAFEARRAY* psa, int32_t index, intptr_t val);  /* Fix 082: x64-safe VarPtr parameter */
void vb6_PA_SetDouble(SAFEARRAY* psa, int32_t index, double val);
void vb6_PA_SetBSTR(SAFEARRAY* psa, int32_t index, BSTR val);
vb6_VARIANT vb6_PA_GetVariant(SAFEARRAY* psa, int32_t index);  /* Fix rev37: 返回 vb6_VARIANT 供 _Generic 装箱 */
int32_t vb6_PA_GetLong(SAFEARRAY* psa, int32_t index);
double vb6_PA_GetDouble(SAFEARRAY* psa, int32_t index);
BSTR vb6_PA_GetBSTR(SAFEARRAY* psa, int32_t index);
int32_t vb6_IsMissing(SAFEARRAY* psa);
int32_t vb6_PA_UBound(SAFEARRAY* psa);
int32_t vb6_PA_LBound(SAFEARRAY* psa);

void vb6_Init(void);
// comctl32 通用控件引导 (ProgressBar/StatusBar/Toolbar/ListView/TreeView 依赖)。
// 由 vb6_Init 自己调用; 这里额外声明以便其它 RTL 单元直接使用。
void vb6_ComCtl_Init(void);
void vb6_Exit(void);
void vb6_End(void);
void vb6_Beep(void);

// P18-C: Option Compare (Text/Binary)
extern int g_vb6_optionCompareText;  // 0=Binary(default), 1=Text
int vb6_StrCmp(const wchar_t* a, const wchar_t* b);  // respects Option Compare// <vbeclipse>: Option Compare 是**按模块**的编译期属性, 所以 codegen 在 Text 模块里
// 直接把字符串比较改发到这条恒文本入口 (而不是靠进程唯一的全局去切语义)。
int vb6_StrCmpT(const wchar_t* a, const wchar_t* b);  // 恒 vbTextCompare 口径

// §11.233 (第二百五十一刀): **二元比较**的 VB6 口径 —— 比到两侧的真实长度, 前缀相同则长者大。
// wcscmp 遇内嵌 NUL 就截断, 于是 `"a" = "a" & Chr$(0)` / `"" = Chr$(0)` 这类全答 True;
// 真机 P364b: C3/C4/C5 = False、C7 (`"a" < "a "`) = True、C11 (`StrComp("a","a ",0)`) = -1。
// 入参仍是 BSTR（发码侧两侧都已折成串）, 长度取 BSTR 头。
int vb6_StrCmpL(const wchar_t* a, const wchar_t* b);
// Fix 048: Missing runtime functions that were generating C4013 warnings

// vb6_SA_Destroy — generic SafeArray destroyer (used by COM class destructor codegen)
// 账 #305 §B220 (第二百二十四刀): "generic" 之前只对 1D 成立 —— 多维定长字段的载体是
// vb6_SafeArrayND* (创建在 cgen_com.cpp 的出厂圈), 硬投成 vb6_SafeArray1D* 在 x86 上把
// data 读成 totalElements (free(0x8) = AV), 在 x64 上则因 data 偏移恰好相同而"看着没事"
// (ND String 那一形静默漏掉全部元素 BSTR)。秩不能看声明: `Dim x()` 再 `ReDim x(1 To 2, 3)`
// 的存储是 1D* 而载体已是 ND ⇒ 只能问运行期 (vb6_SaIs1D 就是为这件事写的)。
// 读数: ai/022 第二百二十三刀。
static inline void vb6_SA_Destroy(void* arr) {
    if (!arr) return;
    if (vb6_SaIs1D(arr)) vb6_SafeArrayDestroy1D((vb6_SafeArray1D*)arr);
    else vb6_SafeArrayDestroyND((vb6_SafeArrayND*)arr);
}

// vb6_DebugAssert — Debug.Assert (no-op in compiled mode)
static inline void vb6_DebugAssert(int32_t cond) {
    (void)cond;  /* no-op: Debug.Assert only active in IDE */
}

// vb6_DebugPrint — Debug.Print (no-op in compiled mode, use DebugPrintStr for actual output)
static inline void vb6_DebugPrint(BSTR s) {
    vb6_DebugPrintStr(s);
}

// Fix <vbeclipse>: LoadRes* 实装 (2026-10-06) — 资源从用户 .res (ResFile32, 链接时
// 已随 exe 进资源段) 用 FindResource/LoadResource 直读。三个函数的实参在 VB6 里
// 本来就是 Variant (LoadResString(101) 数字 id / LoadResData("BIN1","CUSTOM")
// 字符串名都能出现), 所以形参统一 vb6_VARIANT, cgen 侧用 vb6_VariantFromValue
// 包装 (见 cgen_expr_call_builtin_fixup.inc)。找不到资源按 VB6 抛错误 326。
vb6_VARIANT vb6_LoadResData(vb6_VARIANT resourceId, vb6_VARIANT resourceType);
vb6_VARIANT vb6_LoadResPicture(vb6_VARIANT resourceId, vb6_VARIANT resourceType);
vb6_VARIANT vb6_LoadResString(vb6_VARIANT resourceId);

// VB6 全局资源对象 `VB.Global` (vb6.olb VBGlobal 接口的 IDispatch 单例；b990 起覆盖全部 16 个成员)
extern void* vb6_VB_Global;
// b990: VBGlobal.Licenses collection (IDispatch 单例: Count/Item/Add/Remove/Clear)
void* vb6_Licenses_Object(void);
// b992: VB.Global.Screen/.Printer/.Forms/.Printers 晚绑定 IDispatch 单例
// (vbglobal_Invoke 返回它们; Screen/Printer 句柄按 x64 VT_I8 / x86 VT_I4)
void* vb6_Screen_Dispatch(void);
void* vb6_Printer_Dispatch(void);
void* vb6_Forms_Dispatch(void);
void* vb6_Printers_Dispatch(void);
/* b994: Printers(i) 池对象识别 (TypeName 认 Printer; 默认单例之外还有索引对象) */
int32_t vb6_Printer_IsDispatch(void* p);

#ifdef __cplusplus
}
#endif
