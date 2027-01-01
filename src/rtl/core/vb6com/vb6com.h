#pragma once
// vb6com.h - VB6 COM互操作运行时 (P6)
// 独立于vb6rtl.h, 避免VARIANT定义冲突
// 此文件使用Windows原生VARIANT/IDispatch等类型

#include <windows.h>
#include <oleauto.h>
#include <wchar.h>
#include <stdint.h>

#ifdef __cplusplus
extern "C" {
#endif

// Raw vtable call result check: raises the normal VB error on a failed HRESULT
// and returns the original value so it can be used as an expression.
int32_t vb6_RawComCheckHr(int32_t hr, const wchar_t* context);

// CreateObject(progId) - 通过ProgID创建COM对象，返回IDispatch*
void* vb6_CreateObject(const wchar_t* progId);

// 内置正则（C30-10）：顶掉 CreateObject("VBScript.RegExp") 对 vbscript.dll 的依赖。
// 实现见 vb6com_regexp.c（语法/行为以 cscript 跑的 VBScript.RegExp 为基准）。
void* vb6_RegExp_New(void);
int   vb6_RegExp_IsProgramId(const wchar_t* progId);
int   vb6_RegExp_IsInstance(void* obj);
// C30-10 第二十六刀：内置 Scripting.Dictionary
void* vb6_Dict_New(void);
int   vb6_Dict_IsProgramId(const wchar_t* progId);
int   vb6_Dict_IsClassName(const wchar_t* className);
int   vb6_Dict_IsInstance(void* obj);

// b973: native ScriptControl over QuickJS (MSScriptControl.ScriptControl) - Language ignored, JS only
void* vb6_Script_New(void);
int   vb6_Script_IsProgramId(const wchar_t* progId);
int   vb6_Script_IsClassName(const wchar_t* className);
int   vb6_Script_IsInstance(void* obj);

// C30-11: 内置 Scripting.FileSystemObject（ai/040）。第一刀只落纯路径面与存在性；
// 默认**关**（仍走 scrrun，语料 12 份行为一格不变），C3_FSO_NATIVE=1 才抢先拦截。
// b961: native Microsoft ActiveX Data Objects (ADODB) object model.  No msado*.dll/OCX.
int   vb6_Ado_IsProgramId(const wchar_t* progId);
void* vb6_Ado_NewFromProgId(const wchar_t* progId);
int   vb6_Ado_IsClsid(const wchar_t* clsidStr);
void* vb6_Ado_NewFromClsid(const wchar_t* clsidStr, const wchar_t* className);
// b962: native WinHTTP (WinHttp.WinHttpRequest.5.1) — raw IDispatch over winhttp.dll.
// 不加载 winhttpcom.dll；现代 TLS 默认 (TLS1.2|TLS1.3)。见 ai/114。
int   vb6_WinHttp_IsProgramId(const wchar_t* progId);
void* vb6_WinHttp_NewFromProgId(const wchar_t* progId);
int   vb6_WinHttp_IsClsid(const wchar_t* clsidStr);
void* vb6_WinHttp_NewFromClsid(const wchar_t* clsidStr, const wchar_t* className);
// b963: native MSXML object model (DOM/XPath/XSLT/XMLHTTP), version suffixes ignored.
void  vb6_ComRememberProgID(void* disp, const wchar_t* progId);
// b968: drop RTL dispid-cache entries for an object that is about to be freed (shared-vtable native objects).
void  vb6_DispidCacheDropObject(void* obj);
// b970: wrap a project-class instance as an IDispatch wrapper (or return it unchanged).
void* vb6_ComWrapProjectInstance(void* obj);
int   vb6_Msxml_IsProgramId(const wchar_t* progId);
void* vb6_Msxml_NewFromProgId(const wchar_t* progId);
int   vb6_Msxml_IsClsid(const wchar_t* clsidStr);
void* vb6_Msxml_NewFromClsid(const wchar_t* clsidStr, const wchar_t* className);
void* vb6_Fso_New(void);
int   vb6_Fso_IsProgramId(const wchar_t* progId);
int   vb6_Fso_IsClassName(const wchar_t* className);
int   vb6_Fso_IsInstance(void* obj);
int   vb6_Fso_NativeEnabled(void);

// C30-9: 按 **coclass CLSID** 建对象（VB6 `As New <typelib coclass>` 走的同一条路）。
// ProgID 在某些机器上压根不注册（实测本机 32 位视图 ADODB.* 全没注册，只有 CLSID），
// 此时 VB6 能跑、按 ProgID 查必挂 ⇒ 生成码带着符号里的 CLSID 就直接用这一枚。
// className = 源码里那个类名: 运行时自带的类（Collection / StdFont / PropertyBag）必须先由
// vb6_NewVb6RuntimeClass 答 —— 否则 `As New StdFont` 会拿到 oleaut32 的真 StdFont, IFont 的
// hFont/Clone 那两个 vtable 成员就没人答了（tests/combyref271 实测八行据变 False）。
void* vb6_NewObjectClsid(const wchar_t* clsidStr, const wchar_t* className);

// C30-9: VB6 运行时自带实现的类（Collection / StdFont / PropertyBag）的**唯一**答案。
// 命中返回新实例，未命中 NULL（= 不是自带类，调用方走注册表 / CLSID）。
// 两条建对象出口（vb6_NewObject 按名 / vb6_NewObjectClsid 按 CLSID）都先问它。
void* vb6_NewVb6RuntimeClass(const wchar_t* className);

// typelib appobject 全局单例 (VB6 全局对象): 首次按 ProgID CoCreate 并缓存,
// 之后每次调用复用同一实例 (VB6 GlobalMultiUse/appobject 的进程级单例语义 ——
// 同一实例上的状态如 GlobalSettings.Icons 累积的位图在多次访问间保持)。
// 失败返回 NULL (错误已由 vb6_CreateObject raise)。
void* vb6_ComGlobalInstance(const wchar_t* progId);

// GetObject(pathName, progId) - 获取运行中的COM对象
void* vb6_GetObject(const wchar_t* pathName, const wchar_t* progId);

// ============================================================
// Fix 160: 免注册 COM (vbp ComLib= 声明的组件 DLL)
// ============================================================
// cgen 在入口点烘焙的组件表 — 每个元素对应一个 ComLib= DLL 里的一个 coclass.
// vb6_CreateObject 按 ProgID 命中后改走 LoadLibrary+DllGetClassObject, 完全绕开
// 注册表 (与 Object= 控件的免注册路径同款机制). 未命中 → 原有注册表路径.
typedef struct Vb6ComLib {
    const wchar_t* progId;       /* "MyLib.MyClass" */
    const wchar_t* clsidStr;     /* "{XXXXXXXX-...}" — 来自 TYPEATTR->guid, 免注册可得 */
    const wchar_t* coclassName;  /* "MyClass" — progid 缺失时的末段名兜底匹配 */
    const wchar_t* fileName;     /* "bin\mylib.dll" — 相对 exe, 不依赖 CWD */
    ITypeInfo*     dispIface;    /* 免注册默认调度接口 ITypeInfo (vb6_ComLibRegister 加载, 无注册表);
                                     非 NULL 时 vb6_getDispid 经它解析 DISPID, 绕过对象自身
                                     的 GetIDsOfNames (Chilkat 等 typelib 驱动 IDispatch 无需注册 TLB) */
} Vb6ComLib;

/* 免注册 COM 对象 → 默认调度接口 ITypeInfo 查找 (vb6_getDispid 用来解析 DISPID).
 * 命中返回 AddRef 过的 ITypeInfo*, 调用方应 Release; 未命中返回 NULL. */
ITypeInfo* vb6_ComLibLookupTypeInfo(void* disp);

// 注册组件表 (cgen 生成, 入口点调用一次). count 超过 256 截断并打 stderr 警告.
void vb6_ComLibRegister(const Vb6ComLib* libs, int count);

// ============================================================
// 免注册 COM 运行期模式：-ComMode direct|manifest|auto（cgen 只在显式给旗时发一行）
// ============================================================
// 硬约束：direct = 既有 LoadLibrary + DllGetClassObject 直加载，**逐字不变**；
// manifest = 走 ActCtx：优先显式清单，其次 exe 旁 <exe>.manifest，再次按工具包口径
// 运行期合成聚合清单（<file>+<comClass>，不需要 identity）；清单不可用/合成失败/SxS
// 拒绝时明确失败并点名，**不许静默回退**；auto = 默认（有显式清单才走 ActCtx，否则直加载
// 并在 stderr 说明原因；不主动合成，保证存量产物零行为变化）。
#define VB6_COM_MODE_AUTO      0
#define VB6_COM_MODE_DIRECT    1
#define VB6_COM_MODE_MANIFEST  2

void vb6_ComSetMode(int mode);                 // 入口点/环境注入（C3_COM_MODE 亦可）
void vb6_ComSetManifest(const wchar_t* path);  // 客户端 manifest（C3_COM_MANIFEST 亦可）
int  vb6_ComMode(void);

// 取证/诊断（vb6com_manifest.c；tests\tools\com_manifest_probe.c 复用同一份判据）
//   返回 1 = 组件内嵌 RT_MANIFEST 的 <assemblyIdentity> 完整；0 = 不可用，missing 写清缺项。
int vb6_ComManifestInspect(const wchar_t* filePath, wchar_t* ident, int identCch,
                           wchar_t* missing, int missCch);
//   返回 1 = 客户端 manifest 可用（两种口径：<file>+<comClass> 或 <dependentAssembly>）。
int vb6_ComManifestValidateClient(const wchar_t* manifestPath,
                                  wchar_t* missing, int missCch);
//   从外部组件清单（<组件文件名>.manifest）抽出 <file ...>...</file> 块；1 = 抽到。
int vb6_ComManifestExtractFileBlock(const wchar_t* path, wchar_t* out, int cch);

// ActCtx 原语（进程级单例）。成功返回 1，失败 0 并把原因写进 err。
int  vb6_ComActCtxCreate(const wchar_t* manifestPath, wchar_t* err, int errCch);
void vb6_ComActCtxRelease(void);   // vb6_ComExit() 里释放（进程退出路径）
int  vb6_ComActCtxActive(void);

// IsNothing(obj) - 检查对象引用是否为Nothing
int32_t vb6_IsNothing(void* obj);

// ReleaseObject(&ptr) - 释放COM对象引用并置NULL
void vb6_ReleaseObject(void** objPtr);

// 接收者是否真是 COM 对象 (首槽 vtable 的前 7 槽指向可执行内存)。
// 伪装的接收者 (UDT/类实例的地址) 一旦解引用 lpVtbl 就是 AV, 而不是 VB6 的
// "对象不支持此属性或方法" —— 后期绑定与 Release 路径都先用它把这类挡掉。
int32_t vb6_ComIsDispatchable(const void* disp);

// 账 #305 第二百六十二刀 (丙): 晚绑定出口漏掉的「非 IDispatch 接收者」计数。
// 七个出口 (ComCall / ComCallByDispid / ComGetProp / ComGetPropArg / ComSetProp /
// ComSetPropArg / ComSetRef) 现在都会把这种接收者**报一行** (stderr 标记
// C3_LATEBIND_MISS) 并计数; 行为不变 (仍按原路返回空)。
// 判据「非 IDispatch 进晚绑定出口 = 0」按 stderr 里那条标记的条数读。
int32_t vb6_ComLateBindMissCount(void);

// Fix <vbeclipse>: vb6_ReleaseObject 的反向操作 (AddRef), 判据相同 (vb6_ComIsDispatchable)。
// 供 vb6rtl_variant.h 的 vb6_VariantObject / vb6rtl.c 的 vb6_VariantCopy 使用 ——
// Variant 既然在 Clear 时 Release, 构造/拷贝时就必须自己持有一份引用。
void vb6_ComAddRefDispatch(void* p);

// COM后期绑定 (P6.2)
// 返回VARIANT* (Windows VARIANT), 调用方需vb6_ComVarClear释放
void* vb6_ComCall(void* disp, const wchar_t* methodName,
                  void* args, int32_t argc);
void* vb6_ComCallByDispid(void* disp, int32_t dispid,
                         void* args, int32_t argc);
void* vb6_ComGetProp(void* disp, const wchar_t* propName);
void vb6_ComSetProp(void* disp, const wchar_t* propName, void* value);
void vb6_ComSetPropArg(void* disp, const wchar_t* propName, void** args, int32_t argc, void* value);
void vb6_ComSetRef(void* disp, const wchar_t* propName, void* objRef);

// COM VARIANT封装/解封 (P6.2 cgen使用)
// vb6rtl.h通过void*声明这些函数，避免VARIANT类型冲突

// 将BSTR封装为VARIANT (返回堆分配的VARIANT*, 需vb6_ComVarClear释放)
void* vb6_ComPackBSTR(const wchar_t* bstr);

// 将int32_t封装为VARIANT
void* vb6_ComPackInt(int32_t val);

// b990: 指针/句柄宽实参 (LongPtr / hWnd / hDC / hInstance) -> VT_I8 (x64) / VT_I4 (x86)
void* vb6_ComPackLongPtr(intptr_t val);


// 将VB6 Boolean (int32_t: -1=True, 0=False) 封装为VARIANT VT_BOOL
void* vb6_ComPackBool(int32_t val);
// 将double封装为VARIANT
void* vb6_ComPackDouble(double val);
/* C30-10 第二十九刀：Currency 实参必须走 VT_CY，而不是被默认档当成整数截断。
 * 实测（.build/gapprobe）：`d.Add CCur(1.5), "cur"` 以前生成为
 * `vb6_ComPackInt(vb6_CCur(1.5))` ⇒ 对端收到 VT_I4 1（真值 1.5 丢了 0.5）。
 * 内置 Dictionary 存进去的键因此是 `VT_I4 1`，`Exists(CDbl(1.5))` 答 False ——
 * 与真组件（VT_CY 1.5）不一致。C3 里 Currency 用 double 表示（vb6_CCurBSTR 同），
 * 这一档负责把它换回 VT_CY 的 10000 倍定标整数。 */
void* vb6_ComPackCur(double val);

/* C30-10 第二十九刀：`Nothing` 进 Variant 实参必须是 VT_DISPATCH NULL。
 * 实测（同探针）：以前 Nothing 字面量落到默认档，生成 `vb6_ComPackInt(NULL)`
 * ⇒ 对端收到 VT_I4 0，与 Empty/0 撞成同一个键。本函数只吞掉那个
 * `NULL` 实参（发码侧形状一形），产出 VT_DISPATCH + 空指针。 */
void* vb6_ComPackNothing(void* ignored);

// 将void*(IDispatch*)封装为VARIANT (用于对象参数)
void* vb6_ComPackObject(void* obj);

// Fix 160-com-byref: 将对象变量的地址封装为 VT_DISPATCH|VT_BYREF VARIANT,
// 用于 COM 方法的 ByRef 对象出参 (如 Chilkat ObjectOf2/ArrayOf2 的 obj/array 形参)。
// ppObj 指向调用方的 void* 变量; Invoke 写入新指针后, 调用方变量即持有新对象。
void* vb6_ComPackObjectRef(void** ppObj);

// 账 #305 §B224 第二半 (第二百三十九刀): 标量实参按引用打包 (VT_BYREF|型)。
// 真 VB6 晚绑定对带型变量递的就是这一形 (实测 x As Long 被 `Bump(ByRef v As Long)` 写回成 11);
// 按 C 存储宽度分五档 —— Integer/Boolean 都是 2 字节, 不许按 I4 打。
void* vb6_ComPackIntRef(int32_t* p);
void* vb6_ComPackIntegerRef(int16_t* p);
void* vb6_ComPackBoolRef(int16_t* p);
void* vb6_ComPackSingleRef(float* p);
void* vb6_ComPackDoubleRef(double* p);
// 账 #305 §11.143 (第一百六十一刀): 第六档 —— ByRef String (VT_BYREF|VT_BSTR)。
// 改前 String 实参一律按值打包，被调方的写回落在我们的副本上 ⇒ 调用方变量原样不动。
void* vb6_ComPackBSTRRef(BSTR* p);
// 账 #305 §11.146 (第一百六十四刀): 第七/八/九档 —— Byte / Currency / Date。
// 前六档只到 I4/I2/R4/R8/BOOL/BSTR, 这三型改前一律按值打包 ⇒ 写回落空。
void* vb6_ComPackByteRef(uint8_t* p);
void* vb6_ComPackCurRef(int64_t* p);
void* vb6_ComPackDateRef(double* p);

// 富贵竹 FIX-011/012 (账 #610 第341刀): Variant 出参按引用打包 (VT_BYREF|VT_VARIANT)。
// 服务端直写调用方槽 (GetBoundingBox / GetXData 一族); 打包前先经
// vb6_VariantComSlotToRealArray 把槽里上一次调用留下的 C3 描述符换回真
// SAFEARRAY (否则服务端覆写出参前 VariantClear 会把描述符当真 SAFEARRAY
// 销毁, double 数据区被当 BSTR 指针逐个 SysFreeString → 堆损坏)。
// 所有权: VT_BYREF 档 vb6_ComCall 的 epilogue 本来就跳过 VariantClear
// (vb6com_invoke.c:250/:722), 槽归调用方。
void* vb6_ComPackVariantRef(void* pVar);
// 上者的写侧闭环 (实现在 vb6rtl_com.c): 槽挂 C3 一维描述符 → 复制成真
// SAFEARRAY、回收描述符、就地换槽。非数组槽 / 真 SAFEARRAY / ND 原样。
void vb6_VariantComSlotToRealArray(void* pVar);
// FIX-011 调用收尾 (实现在 vb6rtl_com.c): 第一个实参是**调用本身** (C 先求值),
// 返回值原样透传 (Sub 形态当语句发, Function 形态值不断流); 随后逐个把服务端
// 写进出参槽的**真 SAFEARRAY** 归一化回 C3 描述符, 调用方才能按 (0)/(1) 取值。
// ⚠ 本声明**必须留在本头**: 生成码只 include "vb6com.h" —— 缺原型 ⇒ C4013
//   隐式声明, 返回值按 int 截断指针 (x64 崩雷, 记忆 §0 那条 "cl 19.51 直接把
//   隐式声明判成 C2172/C2197/C2198/C2224" 同源)。
void* vb6_ComVariantOuts(void* result, int32_t n, ...);

// Fix 104: 将"省略的实参"封装为 VARIANT (VT_ERROR + DISP_E_PARAMNOTFOUND).
// VB6 遇到 obj.Method a, , c 这类省略实参时, 对该形参位置传的正是这个值 ——
// 接收方 (IDispatch 实现) 据此把"未提供"与"显式传 0/空串"区分开.
// 直接丢弃省略实参会让后续实参前移 (a, , c 被当成 a, c), 即参数错位.
void* vb6_ComPackMissing(void);

// 从VARIANT*解封BSTR (返回BSTR, 需vb6_BSTR_Free释放)
wchar_t* vb6_ComUnpackBSTR(void* variant);

// 从VARIANT*解封int32_t
int32_t vb6_ComUnpackInt(void* variant);

// 从VARIANT*解封double
double vb6_ComUnpackDouble(void* variant);

// 从VARIANT*解封对象(void*/IDispatch*)
void* vb6_ComUnpackObject(void* variant);

// 释放ComCall/ComGetProp返回的VARIANT* (值类型安全: 释清BSTR/数字等)
void vb6_ComVarClear(void* variant);

// 仅释放VARIANT结构体, 不清除内容 (对象引用已转移给调用方)
void vb6_ComVarFree(void* variant);
/* b975 (AnimatedChart): UDT <- 晚绑定结果 (SAFEARRAY(VT_UI1) 字节快照) 反解, 见 vb6com_pack.c */
void vb6_ComUnpackUdt(void* dst, int32_t cbDst, void* variant);

// 一体化COM辅助函数 (内部处理临时VARIANT清理, cgen直接使用)

// COM方法调用→对象 (内部UnpackObject+VarFree)
void* vb6_GetControlPicture(void* hwnd);
void* vb6_PictureHandleOf(void* picture, int32_t* kind);
void* vb6_ComCallObject(void* disp, const wchar_t* methodName,
                        void* args, int32_t argc);
// COM**默认成员**调用→对象: `coll(idx)` 的 VB6 语义是 DISPID_VALUE(0), 不是按名
// "Item"。名字表里没有 "Item" 时 (Codejock 的 ReportColumns/Actions 一族默认成员
// 叫 Column/Action) 按名找一律 DISP_E_MEMBERNOTFOUND ⇒ 交回 NULL。
void* vb6_ComCallObjectDefault(void* disp, void* args, int32_t argc);
/* C30-9: 取对象的**默认成员值** (DISPID_VALUE) —— `Trim(rst.Fields(1))` /
 * `CStr(obj)` 这类「对象当标量用」的唯一出口。返回堆上 VARIANT，
 * 由调用方交 vb6_VariantFromComResult 吃掉；NULL = 无默认成员。 */
void* vb6_ComGetDefaultValue(void* disp);
/* 账 042: 默认成员的**带实参**值调用 (返回堆上 VARIANT*，交 vb6_VariantFromComResult
 * 吃掉；NULL = 无默认成员)。`v(k)` 里 v 持对象的那一支用它 ——
 * ComCallObjectDefault 只答「结果是对象」，标量默认成员 (Item/Fields) 会静默空。 */
void* vb6_ComCallDefaultVariant(void* disp, void* args, int32_t argc);
// COM方法调用→BSTR (内部UnpackBSTR+VarClear)
wchar_t* vb6_ComCallBSTR(void* disp, const wchar_t* methodName,
                         void* args, int32_t argc);
// COM方法调用→int32_t (内部UnpackInt+VarClear)
int32_t vb6_ComCallInt(void* disp, const wchar_t* methodName,
                       void* args, int32_t argc);
// C30-11 后记: COM方法调用→VB6 Boolean (-1/0; 与 ComCallInt 同一发调用, 只为分档)
int32_t vb6_ComCallBool(void* disp, const wchar_t* methodName,
                        void* args, int32_t argc);
// COM方法调用→double (内部UnpackDouble+VarClear)
double vb6_ComCallDouble(void* disp, const wchar_t* methodName,
                         void* args, int32_t argc);

// COM属性Get→BSTR (内部UnpackBSTR+VarClear)
wchar_t* vb6_ComGetStringProp(void* disp, const wchar_t* propName);
// COM属性Get→int32_t (内部UnpackInt+VarClear)
int32_t vb6_ComGetIntProp(void* disp, const wchar_t* propName);
// COM属性Get→intptr_t (LongPtr: 句柄/指针; 兼容 32/64 位整数变体)
intptr_t vb6_ComGetLongPtrProp(void* disp, const wchar_t* propName);
// COM属性Get→double (内部UnpackDouble+VarClear)
double vb6_ComGetDoubleProp(void* disp, const wchar_t* propName);
// COM属性Get→对象 (内部UnpackObject+VarFree)
void* vb6_ComGetObjectProp(void* disp, const wchar_t* propName);
// `Set <接口类型变量> = <对象>` 的类型检查 (VB6: 不符 = 错误 13):
// 是本宿主托管的 OCX 控件时按控件类名比对该接口名, 不符返回 NULL;
// 其余对象原样返回 (普通 COM 对象 / 工程类 / 宿主包装器都不受影响)。
void* vb6_ComObjectTypeCast(void* obj, const wchar_t* typeName);
// TypeLib COM 接口变量间的 Set 赋值：按目标 IID QueryInterface（失败返回 NULL）。
void* vb6_ComInterfaceCastIid(void* obj, const wchar_t* iidStr);

// 参数化属性Get (带参数, 如Dictionary.Item(key))
// 内部使用DISPATCH_METHOD|DISPATCH_PROPERTYGET组合标志
void* vb6_ComGetPropArg(void* disp, const wchar_t* propName,
                        void* args, int32_t argc);
wchar_t* vb6_ComGetPropertyString(void* disp, const wchar_t* propName,
                                   void* args, int32_t argc);
int32_t vb6_ComGetPropertyInt(void* disp, const wchar_t* propName,
                               void* args, int32_t argc);
double vb6_ComGetPropertyDouble(void* disp, const wchar_t* propName,
                                 void* args, int32_t argc);
void* vb6_ComGetPropertyObject(void* disp, const wchar_t* propName,
                                void* args, int32_t argc);
void* vb6_ComGetPropertyVariant(void* disp, const wchar_t* propName,
                                 void* args, int32_t argc);

// ============================================================
// P6.3: COM前期绑定运行时支持 (vtable直接调用)
// ============================================================

// QueryInterface获取指定接口指针 (用于前期绑定初始化)
// iidStr: IID字符串 (如 "{2A0A3E20-...}")
// 返回: 请求的接口指针, 失败返回NULL
void* vb6_ComQI(void* obj, const char* iidStr);

// 创建前期绑定COM对象: CreateObject + QI
// progId: ProgID, iidStr: 目标接口IID
// 返回: 接口指针 (前期绑定类型), 失败返回NULL
void* vb6_ComCreateTyped(const wchar_t* progId, const char* iidStr);

// 释放前期绑定COM对象 (与ReleaseObject类似, 但针对接口指针)
void vb6_ComReleaseTyped(void** objPtr);

// vtable直接调用辅助函数 (P6.3 cgen使用)
// obj: 接口指针, vtIndex: vtable偏移量
// 参数通过va_list传递, 返回值从VARIANT解封

// vtable调用→void (无返回值/丢弃)
void vb6_ComVtableCallVoid(void* obj, int32_t vtIndex, ...);

// vtable调用→BSTR
wchar_t* vb6_ComVtableGetBSTR(void* obj, int32_t vtIndex, ...);

// vtable调用→int32_t
int32_t vb6_ComVtableGetInt(void* obj, int32_t vtIndex, ...);

// vtable调用→double
double vb6_ComVtableGetDouble(void* obj, int32_t vtIndex, ...);

// vtable调用→对象(void*)
void* vb6_ComVtableGetObject(void* obj, int32_t vtIndex, ...);

// vtable调用→通用void* (VARIANT结果)
void* vb6_ComVtableGetVoid(void* obj, int32_t vtIndex, ...);

// COM初始化/退出 (由vb6_Init/vb6_Exit调用)
// P13.21: IConnectionPointContainer / Advise support (WithEvents)
// Connect a COM object's event source to a sink (IDispatch-based callback)
int vb6_ComAdvise(void* obj, const char* riidStr, void* sink, int* adviseCookie);
int vb6_ComUnadvise(void* obj, const char* riidStr, int adviseCookie);

// P13.22: Create a generic IDispatch event sink
// Maps DISPID (event IDs) to callback functions
// sourceIid: optional source interface IID (for dispinterface event sinks)
// handler: consumer object passed to each callback as first argument
void* vb6_CreateEventSink(const int* dispids, void** callbacks, int count, const IID* sourceIid, void* handler);
void vb6_FreeEventSink(void* sink);
void vb6_ComInit(void);
void vb6_ComExit(void);


// P22-11: For Each COM collection (IEnumVARIANT)
void* vb6_ForEach_Init(void* disp);       // Call _NewEnum, return IEnumVARIANT*
// 账 #257 第十五层: 集合是**工程类实例**时 (不是 IDispatch) 用它的 NewEnum 接口直接建枚举
void* vb6_ForEach_InitFromEnumIface(void* pEnumRaw);

// P3 缺口②: `For Each x In <Variant 数组本体>` —— 传入 VARIANT* 的地址;
// 整只 VARIANT 里是 SafeArray 时按 VB6 的线性序/元素类型枚举, 否则与
// `vb6_ForEach_Init(vb6_VariantToObjectVal(v))` 逐字同义 (实现见 vb6rtl_array.c)。
void* vb6_ForEach_InitVariant(void* vp);

// For Each Form In Forms: RTL 窗体注册表 (vb6_Forms_Register) 的合成枚举器。
// 元素 = 窗体 HWND 的宿主包装 (真 IDispatch, .Controls 走宿主 Controls 应答)。
void* vb6_ForEach_InitForms(void);
/* b984: 控件数组 For Each 合成枚举器; arr 传 &vb6_arr_<控件名> */
struct vb6_CtrlArr;
void* vb6_ForEach_InitCtrlArr(const struct vb6_CtrlArr* arr);
int32_t vb6_ForEach_Next(void* enumPtr, VARIANT* outVar);  // Next element, returns 1=ok 0=done
void vb6_ForEach_Release(void* enumPtr);  // Release IEnumVARIANT

// 账 #308 · 第五百四十九刀 (b974): 通用枚举器 (vb6com_enum.c).
// VB 侧 NewEnumOf(Me) 的发码终点: 接管一枚 IDispatch 引用 (所有权转移), 按 Count / Item(i)
// (1 基) 晚绑定拉元素, 返回 IEnumVARIANT* (void*). 见 cgen_expr_call_builtin_pre.inc 的 newenumof 段.
void* vb6_EnumVariant_FromDispatchOwned(void* pdispOwned);

// ---- Fix 218-decl-xmod: 跨模块 Declare 的转发桩原型 ----
// 由来 (江西省医保药品查询系统 实测): `Declare Function HtmlHelp Lib "hhctrl.ocx"
// Alias "HtmlHelpA"` 写在 Module1.bas, 调用点却在 main.frm。cgen 的 Declare 包装
// (vb6_lwa_*, 以及 vb6_di_* 的 extern 声明) 只发在**声明模块自己的头文件**里,
// 而 cgen 只为「已解析的跨模块符号」发 #include —— 调用方模块根本看不到那两样。
// 于是 cgen 侧改道发 vb6_di_<导出名> (见 cgen_decl_api.cpp 的 declareDiTargets),
// 但**未声明的调用点会被 MSVC 当成 cdecl int 函数** ⇒ 期望 `_vb6_di_HtmlHelpA`,
// 而 RTL 里的定义是 __stdcall ⇒ 实际符号 `_vb6_di_HtmlHelpA@16` ⇒ LNK2019:
//   Main.obj : error LNK2019: 无法解析的外部符号 _vb6_di_HtmlHelpA
// 所以原型必须出现在**每个生成 .c 都会包含**的头里。本头正是那个头
// (生成代码固定 include "vb6com.h")。
// 口子用与 cgen 生成的**同一枚 guard 名**与**同一串签名**: 两边同时可见时
// 后到的那份被 guard 挡掉; 只有本头可见时调用点也拿得到 __stdcall 声明。
// 签名必须与 src/rtl/core/di/vb6_di_stubs.c 的定义逐字一致 (stdcall 修饰名拼的是
// 参数总字节数, 少一个参数就又是 LNK2019)。
/* vb6_di_lib: hhctrl.ocx */
#ifndef VB6_DI_HtmlHelpW_DEFINED
#define VB6_DI_HtmlHelpW_DEFINED
extern intptr_t __stdcall vb6_di_HtmlHelpW(intptr_t hwndCaller, BSTR pszFile, intptr_t uCommand, void* dwData);
#endif
#ifndef VB6_DI_HtmlHelpA_DEFINED
#define VB6_DI_HtmlHelpA_DEFINED
extern intptr_t __stdcall vb6_di_HtmlHelpA(intptr_t hwndCaller, BSTR pszFile, intptr_t uCommand, void* dwData);
#endif

#ifdef __cplusplus
}
#endif
