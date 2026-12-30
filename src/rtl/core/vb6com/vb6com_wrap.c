// vb6com_wrap.c - vb6com 模块拆分: 类型化调用包装 + 属性便捷读取 + QI/vtable 直调
// 由 vb6com.c 按 COM 调用层次拆分而来 (纯搬移, 零行为改动)

#include "vb6com.h"
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include "vb6com_internal.h"


/* b888: 工程类包装器直调快路的外层包装（见 vb6comserver_obj.c 的
 * vb6_ComObject_TryInvokeFast）。返回 1 = 快路已处理（成功或已按原口径
 * vb6_ComCheckError 报错，out 已被 VariantInit）；返回 0 = 未命中，
 * 调用方原位走旧路，实参所有权也仍归旧路。 */
static int vb6_ComWrapFastInvoke(void* disp, const wchar_t* name, WORD flags,
                                 void* args_void, int32_t argc, VARIANT* out,
                                 const wchar_t* context) {
    EXCEPINFO ex;
    int32_t handled = 0;
    memset(&ex, 0, sizeof(ex));
    VariantInit(out);
    if (!disp || !name) return 0;
    HRESULT hr = vb6_ComObject_TryInvokeFast(disp, name, flags, args_void, argc,
                                             out, &ex, &handled);
    if (!handled) return 0;
    if (FAILED(hr)) {
        vb6_ComCheckError(hr, &ex, context);
        VariantClear(out);
        VariantInit(out);
    }
    return 1;
}

/* 快路只接 0/1 个标量实参；被它接住后打包盒里只有标量（无串/对象引用），
 * 与 vb6com_invoke.c 的 DropPackedArgs 同口径释放即可。 */
static void vb6_ComWrapFreeFastArgs(void* args_void, int32_t argc) {
    VARIANT** a = (VARIANT**)args_void;
    if (!a) return;
    for (int32_t i = 0; i < argc; i++) {
        VARIANT* v = a[i];
        if (!v) continue;
        if (!(v->vt & VT_BYREF)) VariantClear(v);
        free(v);
    }
}


// ============================================================
// 一体化COM辅助函数 (P6.2 cgen直接使用, 内部处理临时VARIANT清理)
// ============================================================

// COM方法调用, 返回对象 (IDispatch*) — 内部完成Unpack+VarFree
// methodName == NULL: **默认成员**调用 (`coll(idx)`)。VB6 把它编到 DISPID_VALUE(0),
// 从不按名字 "Item" 找; 详见 vb6com_invoke.c 的 vb6_ComCallObjectDefault。
void* vb6_ComCallObject(void* disp, const wchar_t* methodName,
                        void* args_void, int32_t argc) {
    if (!methodName) return vb6_ComCallObjectDefault(disp, args_void, argc);
    VARIANT* pv = (VARIANT*)vb6_ComCall(disp, methodName, args_void, argc);
    if (!pv) return NULL;
    void* obj = NULL;
    if (pv->vt == VT_DISPATCH) {
        // czUI fix: Pack 侧可能包了宿主包装器 (字体/集合等 RTL 伪对象),
        // 解包还原原始对象 — ctl 代码按结构体字段直接访问
        extern void* vb6_UC_UnwrapHost(void* obj);
        obj = vb6_UC_UnwrapHost((void*)pv->pdispVal);  // 转移引用所有权
    } else if (pv->vt == VT_UNKNOWN) {
        pv->punkVal->lpVtbl->QueryInterface(pv->punkVal, &IID_IDispatch, &obj);
        // QueryInterface增加了refcount, 需要Release原引用
        // 但原引用在VarFree中不会Release, 所以不需要额外操作
    } else if (pv->vt != VT_EMPTY && pv->vt != VT_NULL) {
        // 尝试转换为IDispatch
        VARIANT vObj;
        VariantInit(&vObj);
        if (SUCCEEDED(VariantChangeType(&vObj, pv, 0, VT_DISPATCH))) {
            obj = (void*)vObj.pdispVal;
        }
        VariantClear(&vObj);
    }
    if (GetEnvironmentVariableW(L"C3_COM_TRACE", NULL, 0) > 0) {
        fprintf(stderr, "[C3_COM] CallObject: disp=%p method=%ls vt=%d -> obj=%p (pre-unwrap=%p)\n",
                disp, methodName, pv ? pv->vt : -1, obj,
                (pv && pv->vt == VT_DISPATCH) ? (void*)pv->pdispVal : NULL);
        fflush(stderr);
    }
    vb6_ComVarFree(pv);  // 仅释放结构体, 不Release pdispVal
    return obj;
}

// COM方法调用, 返回BSTR — 内部完成Unpack+VarClear
wchar_t* vb6_ComCallBSTR(void* disp, const wchar_t* methodName,
                         void* args_void, int32_t argc) {
    {
        VARIANT fast;
        if (vb6_ComWrapFastInvoke(disp, methodName, DISPATCH_METHOD, args_void, argc,
                                  &fast, L"ComCall")) {
            vb6_ComWrapFreeFastArgs(args_void, argc);
            BSTR result = vb6_ComUnpackBSTR(&fast);
            VariantClear(&fast);
            return result;
        }
    }
    VARIANT* pv = (VARIANT*)vb6_ComCall(disp, methodName, args_void, argc);
    if (!pv) return NULL;
    BSTR result = vb6_ComUnpackBSTR(pv);
    vb6_ComVarClear(pv);  // 安全: UnpackBSTR已复制字符串内容
    return result;
}

// COM方法调用, 返回int32_t — 内部完成Unpack+VarClear
int32_t vb6_ComCallInt(void* disp, const wchar_t* methodName,
                       void* args_void, int32_t argc) {
    {
        VARIANT fast;
        if (vb6_ComWrapFastInvoke(disp, methodName, DISPATCH_METHOD, args_void, argc,
                                  &fast, L"ComCall")) {
            vb6_ComWrapFreeFastArgs(args_void, argc);
            int32_t result = vb6_ComUnpackInt(&fast);
            VariantClear(&fast);
            return result;
        }
    }
    VARIANT* pv = (VARIANT*)vb6_ComCall(disp, methodName, args_void, argc);
    if (!pv) return 0;
    int32_t result = vb6_ComUnpackInt(pv);
    vb6_ComVarClear(pv);
    return result;
}

// C30-11 后记: COM方法调用, 返回 **VB6 Boolean** (-1/0) —— 与 vb6_ComCallInt 同一发调用,
// 只在**名字**上分档。为什么要单独一枚:
//   前期绑定的 Boolean 返回以前发 vb6_ComCallInt, 交回 int32_t ⇒ 装箱站给它装成
//   VT_I4(-1) / VT_I2, 而 VB6 里 `v = fso.FileExists(p)` 的 VarType(v) 是 11(Boolean);
//   于是 CStr(v) 答 "-1" 而不是 "True"。装箱 / CStr / Debug.Print 三站按这个**前缀**
//   分诊 (与 ComGetStringProp / ComCallBSTR 那几档同一手法), 不发码就分不出 Boolean
//   与 Integer (两者 C 侧同为 int32_t)。语义 (真值、-1/0、算术 Not) 一字不改。
int32_t vb6_ComCallBool(void* disp, const wchar_t* methodName,
                        void* args_void, int32_t argc) {
    {
        VARIANT fast;
        if (vb6_ComWrapFastInvoke(disp, methodName, DISPATCH_METHOD, args_void, argc,
                                  &fast, L"ComCall")) {
            vb6_ComWrapFreeFastArgs(args_void, argc);
            int32_t result = vb6_ComUnpackInt(&fast);
            VariantClear(&fast);
            return result ? -1 : 0;
        }
    }
    VARIANT* pv = (VARIANT*)vb6_ComCall(disp, methodName, args_void, argc);
    if (!pv) return 0;
    int32_t result = vb6_ComUnpackInt(pv);
    vb6_ComVarClear(pv);
    return result ? -1 : 0;
}

// COM方法调用, 返回double — 内部完成Unpack+VarClear
double vb6_ComCallDouble(void* disp, const wchar_t* methodName,
                         void* args_void, int32_t argc) {
    {
        VARIANT fast;
        if (vb6_ComWrapFastInvoke(disp, methodName, DISPATCH_METHOD, args_void, argc,
                                  &fast, L"ComCall")) {
            vb6_ComWrapFreeFastArgs(args_void, argc);
            double result = vb6_ComUnpackDouble(&fast);
            VariantClear(&fast);
            return result;
        }
    }
    VARIANT* pv = (VARIANT*)vb6_ComCall(disp, methodName, args_void, argc);
    if (!pv) return 0.0;
    double result = vb6_ComUnpackDouble(pv);
    vb6_ComVarClear(pv);
    return result;
}

// COM属性Get, 返回BSTR — 内部完成Unpack+VarClear
wchar_t* vb6_ComGetStringProp(void* disp, const wchar_t* propName) {
    {
        VARIANT fast;
        if (vb6_ComWrapFastInvoke(disp, propName, DISPATCH_METHOD | DISPATCH_PROPERTYGET,
                                  NULL, 0, &fast, L"ComGetProp")) {
            BSTR result = vb6_ComUnpackBSTR(&fast);
            VariantClear(&fast);
            return result;
        }
    }
    VARIANT* pv = (VARIANT*)vb6_ComGetProp(disp, propName);
    if (!pv) {
        if (GetEnvironmentVariableW(L"C3_OCX_TRACE", NULL, 0) > 0)
            fprintf(stderr, "[C3_GSPROP] '%ls' -> NULL (调用失败)\n", propName ? propName : L"?");
        return NULL;
    }
    BSTR result = vb6_ComUnpackBSTR(pv);
    if (GetEnvironmentVariableW(L"C3_OCX_TRACE", NULL, 0) > 0)
        fprintf(stderr, "[C3_GSPROP] '%ls' srcVT=%d -> '%ls'\n", propName ? propName : L"?",
                (int)pv->vt, result ? result : L"(null)");
    vb6_ComVarClear(pv);  // 安全: UnpackBSTR已复制字符串内容
    return result;
}

// COM属性Get, 返回int32_t — 内部完成Unpack+VarClear
int32_t vb6_ComGetIntProp(void* disp, const wchar_t* propName) {
    {
        VARIANT fast;
        if (vb6_ComWrapFastInvoke(disp, propName, DISPATCH_METHOD | DISPATCH_PROPERTYGET,
                                  NULL, 0, &fast, L"ComGetProp")) {
            int32_t result = vb6_ComUnpackInt(&fast);
            VariantClear(&fast);
            return result;
        }
    }
    VARIANT* pv = (VARIANT*)vb6_ComGetProp(disp, propName);
    if (!pv) return 0;
    int32_t result = vb6_ComUnpackInt(pv);
    vb6_ComVarClear(pv);
    return result;
}

// COM属性Get, 返回intptr_t (LongPtr: 句柄/指针) — 兼容 32/64 位整数变体
intptr_t vb6_ComGetLongPtrProp(void* disp, const wchar_t* propName) {
    {
        VARIANT fast;
        if (vb6_ComWrapFastInvoke(disp, propName, DISPATCH_METHOD | DISPATCH_PROPERTYGET,
                                  NULL, 0, &fast, L"ComGetProp")) {
            intptr_t result;
            if (fast.vt == VT_I8) result = (intptr_t)fast.llVal;
            else if (fast.vt == VT_UI8) result = (intptr_t)fast.ullVal;
            else result = (intptr_t)vb6_ComUnpackInt(&fast);
            VariantClear(&fast);
            return result;
        }
    }
    VARIANT* pv = (VARIANT*)vb6_ComGetProp(disp, propName);
    if (!pv) return 0;
    intptr_t result;
    if (pv->vt == VT_I8) result = (intptr_t)pv->llVal;
    else if (pv->vt == VT_UI8) result = (intptr_t)pv->ullVal;
    else result = (intptr_t)vb6_ComUnpackInt(pv);
    vb6_ComVarClear(pv);
    return result;
}

// COM属性Get, 返回double — 内部完成Unpack+VarClear
double vb6_ComGetDoubleProp(void* disp, const wchar_t* propName) {
    {
        VARIANT fast;
        if (vb6_ComWrapFastInvoke(disp, propName, DISPATCH_METHOD | DISPATCH_PROPERTYGET,
                                  NULL, 0, &fast, L"ComGetProp")) {
            double result = vb6_ComUnpackDouble(&fast);
            VariantClear(&fast);
            return result;
        }
    }
    VARIANT* pv = (VARIANT*)vb6_ComGetProp(disp, propName);
    if (!pv) return 0.0;
    double result = vb6_ComUnpackDouble(pv);
    vb6_ComVarClear(pv);
    return result;
}

// COM属性Get, 返回对象 — 内部完成Unpack+VarFree
void* vb6_ComGetObjectProp(void* disp, const wchar_t* propName) {
    {
        VARIANT fast;
        if (vb6_ComWrapFastInvoke(disp, propName, DISPATCH_METHOD | DISPATCH_PROPERTYGET,
                                  NULL, 0, &fast, L"ComGetProp")) {
            void* obj = NULL;
            if (fast.vt == VT_DISPATCH) {
                obj = (void*)fast.pdispVal;
                fast.vt = VT_EMPTY;          /* 引用所有权转交调用方，不再 Release */
            } else if (fast.vt == VT_UNKNOWN) {
                if (fast.punkVal) {
                    HRESULT hrq = fast.punkVal->lpVtbl->QueryInterface(fast.punkVal, &IID_IDispatch, &obj);
                    if (FAILED(hrq) || !obj) {
                        /* b965: 非 IDispatch 的 IUnknown (IStream 等) 直接交 IUnknown */
                        obj = (void*)fast.punkVal;
                        fast.vt = VT_EMPTY;
                    }
                }
            } else if (fast.vt != VT_EMPTY && fast.vt != VT_NULL) {
                obj = NULL;
            }
            VariantClear(&fast);
            return obj;
        }
    }
    VARIANT* pv = (VARIANT*)vb6_ComGetProp(disp, propName);
    if (!pv) return NULL;
    void* obj = NULL;
    if (pv->vt == VT_DISPATCH) {
        obj = (void*)pv->pdispVal;
    } else if (pv->vt == VT_UNKNOWN) {
        if (pv->punkVal) {
            HRESULT hrq = pv->punkVal->lpVtbl->QueryInterface(pv->punkVal, &IID_IDispatch, &obj);
            if (FAILED(hrq) || !obj) {
                /* b965: 非 IDispatch 的 IUnknown (IStream 等) 直接交 IUnknown */
                obj = (void*)pv->punkVal;
                pv->punkVal = NULL;
            }
        }
        }
    /* 账 #305 第三百四十刀: 标量 (I4/BSTR/...) 一律不算对象。原先对
     * VT_EMPTY/NULL 以外的档做 VariantChangeType(.., VT_DISPATCH) —— 数值会被
     * 强转成 pdispVal=数值 (GUISample: GlobalSettings.Icons 走到这一格交回
     * VT_I4=13 => obj=0xD => vb6_ComPackObject 对 0xD AddRef => AV)。
     * VB6 语义里 对象属性/方法读到标量 = Nothing, 交 NULL。 */
    else if (pv->vt != VT_EMPTY && pv->vt != VT_NULL) {
        obj = NULL;
    }
    if (GetEnvironmentVariableW(L"C3_COM_TRACE", NULL, 0) > 0) {
        fprintf(stderr, "[C3_COM] GetObjectProp obj: disp=%p prop=%ls vt=%d -> obj=%p\n",
                disp, propName, pv ? pv->vt : -1, obj); fflush(stderr);
    }
    vb6_ComVarFree(pv);  // 仅释放结构体, 不Release pdispVal
    return obj;
}

// ============================================================
// 参数化属性Get (带参数, 如Dictionary.Item(key))
// ============================================================

// 参数化属性Get→BSTR
wchar_t* vb6_ComGetPropertyString(void* disp, const wchar_t* propName,
                                   void* args, int32_t argc) {
    VARIANT* pv = (VARIANT*)vb6_ComGetPropArg(disp, propName, args, argc);
    if (!pv) return NULL;
    BSTR result = vb6_ComUnpackBSTR(pv);
    vb6_ComVarClear(pv);
    return result;
}

// 参数化属性Get→int32_t
int32_t vb6_ComGetPropertyInt(void* disp, const wchar_t* propName,
                               void* args, int32_t argc) {
    VARIANT* pv = (VARIANT*)vb6_ComGetPropArg(disp, propName, args, argc);
    if (!pv) return 0;
    int32_t result = vb6_ComUnpackInt(pv);
    vb6_ComVarClear(pv);
    return result;
}

// 参数化属性Get→double
double vb6_ComGetPropertyDouble(void* disp, const wchar_t* propName,
                                 void* args, int32_t argc) {
    VARIANT* pv = (VARIANT*)vb6_ComGetPropArg(disp, propName, args, argc);
    if (!pv) return 0.0;
    double result = vb6_ComUnpackDouble(pv);
    vb6_ComVarClear(pv);
    return result;
}

// 参数化属性Get→对象
void* vb6_ComGetPropertyObject(void* disp, const wchar_t* propName,
                                void* args, int32_t argc) {
    VARIANT* pv = (VARIANT*)vb6_ComGetPropArg(disp, propName, args, argc);
    if (!pv) return NULL;
    void* obj = NULL;
    if (pv->vt == VT_DISPATCH) {
        obj = (void*)pv->pdispVal;
    } else if (pv->vt == VT_UNKNOWN) {
        if (pv->punkVal) {
            HRESULT hrq = pv->punkVal->lpVtbl->QueryInterface(pv->punkVal, &IID_IDispatch, &obj);
            if (FAILED(hrq) || !obj) {
                /* b965: 非 IDispatch 的 IUnknown (IStream 等) 直接交 IUnknown */
                obj = (void*)pv->punkVal;
                pv->punkVal = NULL;
            }
        }
        }
    /* 账 #305 第三百四十刀: 标量 (I4/BSTR/...) 一律不算对象。原先对
     * VT_EMPTY/NULL 以外的档做 VariantChangeType(.., VT_DISPATCH) —— 数值会被
     * 强转成 pdispVal=数值 (GUISample: GlobalSettings.Icons 走到这一格交回
     * VT_I4=13 => obj=0xD => vb6_ComPackObject 对 0xD AddRef => AV)。
     * VB6 语义里 对象属性/方法读到标量 = Nothing, 交 NULL。 */
    else if (pv->vt != VT_EMPTY && pv->vt != VT_NULL) {
        obj = NULL;
    }
    vb6_ComVarFree(pv);
    return obj;
}

// 参数化属性Get→VARIANT (保留原样, 用于Variant变量赋值)
// 注意: 返回的VARIANT*需要调用方用vb6_ComVarClear释放
void* vb6_ComGetPropertyVariant(void* disp, const wchar_t* propName,
                                 void* args, int32_t argc) {
    return vb6_ComGetPropArg(disp, propName, args, argc);
}

// ============================================================
// P6.3: COM前期绑定运行时 (vtable直接调用)

// ============================================================
// P6.3: COM前期绑定运行时 (vtable直接调用)
// ============================================================

void* vb6_ComQI(void* obj, const char* iidStr) {
    if (!obj || !iidStr) return NULL;
    IID iid;
    wchar_t iidWide[64];
    int len = 0;
    for (; iidStr[len] && len < 63; len++) iidWide[len] = (wchar_t)iidStr[len];
    iidWide[len] = 0;
    HRESULT hr = IIDFromString(iidWide, &iid);
    if (FAILED(hr)) return NULL;
    void* pv = NULL;
    hr = vb6_UnknownQI(obj, &iid, &pv);
    if (FAILED(hr)) return NULL;
    return pv;
}

void* vb6_ComCreateTyped(const wchar_t* progId, const char* iidStr) {
    void* disp = vb6_CreateObject(progId);
    if (!disp) return NULL;
    /* C30-10 第二十八刀：内置对象（Dictionary / RegExp）只实现 IDispatch ——
     * scrrun / vbscript 的 typelib 接口（IID_IDictionary / IID_IRegExp2）我们并不实现，
     * QI 必失败。而「声明成类名」的槽位（`Dim d As Dictionary`）生成的正是
     * vb6_ComCreateTyped(progId, iidStr)：一旦按 QI 结果返回，槽位就变 NULL，
     * 实测 tests/test_com_default_prop 的 7 条 [C3_LATEBIND_MISS] 就是这么来的。
     * 下游成员调用全部按名字走（vb6_ComCall*），不靠那层类型化接口，
     * 所以内置对象直接交回自己的 IDispatch（AddRef 已由创建时给到 1）。
     *
     * C30-11 内置 FileSystemObject 踩的是同一个坑，而且更直接：
     * `Dim fso As FileSystemObject` 生成的就是 vb6_ComCreateTyped(progId, IFileSystem3 的 IID)，
     * 我们只答 IDispatch ⇒ QI 失败 ⇒ 槽位 NULL ⇒ GL 日志记 3/2 条 C3_LATEBIND_MISS
     * （run 44212135311 的 bas#2 就是这么红的）。跟 Dictionary/RegExp 同一条口径：交回自己。 */
    {
        int isBuiltinInstance = 0;
#ifndef C3_RTL_NO_DICT
        if (vb6_Dict_IsInstance(disp)) isBuiltinInstance = 1;
#endif
#ifndef C3_RTL_NO_REGEXP
        if (!isBuiltinInstance && vb6_RegExp_IsInstance(disp)) isBuiltinInstance = 1;
#endif
#ifndef C3_RTL_NO_FSO
        if (!isBuiltinInstance && vb6_Fso_IsInstance(disp)) isBuiltinInstance = 1;
#endif
        if (isBuiltinInstance) return disp;
    }
    void* iface = vb6_ComQI(disp, iidStr);
    vb6_UnknownRelease(disp);
    return iface;
}

void vb6_ComReleaseTyped(void** objPtr) {
    if (objPtr && *objPtr) {
        /* b907: 统一走安全释放 —— 生成码的 `Set x = Nothing (early bound)` 会把
         * UserControl.Font 这类宿主伪对象（首字段是 BSTR，不是 vtable）递进来；
         * 旧实现直接 vb6_UnknownRelease 解 lpVtbl->Release ⇒ 跳字体名字串 0x61006D。 */
        extern void vb6_ReleaseObject(void** objPtr);
        vb6_ReleaseObject(objPtr);
    }
}

void vb6_ComVtableCallVoid(void* obj, int32_t vtIndex, ...) {
    if (!obj) return;
    void** vtable = *(void***)obj;
    if (!vtable || vtIndex < 0) return;
}

wchar_t* vb6_ComVtableGetBSTR(void* obj, int32_t vtIndex, ...) {
    if (!obj) return NULL;
    void** vtable = *(void***)obj;
    if (!vtable || vtIndex < 0) return NULL;
    typedef HRESULT(__stdcall* GetBSTRMethod)(void*, BSTR*);
    GetBSTRMethod fn = (GetBSTRMethod)vtable[vtIndex];
    BSTR result = NULL;
    fn(obj, &result);
    if (!result) return NULL;
    return result;  // Already OLE BSTR, caller uses vb6_BSTR_Free (SysFreeString)
}

int32_t vb6_ComVtableGetInt(void* obj, int32_t vtIndex, ...) {
    if (!obj) return 0;
    void** vtable = *(void***)obj;
    if (!vtable || vtIndex < 0) return 0;
    typedef HRESULT(__stdcall* GetVarMethod)(void*, VARIANT*);
    GetVarMethod fn = (GetVarMethod)vtable[vtIndex];
    VARIANT v; VariantInit(&v); fn(obj, &v);
    int32_t result = 0;
    if (v.vt == VT_I4) result = v.lVal;
    else if (v.vt == VT_I2) result = v.iVal;
    else if (v.vt == VT_BOOL) result = (v.boolVal != 0) ? -1 : 0;
    else if (v.vt == VT_R8) result = (int32_t)v.dblVal;
    else if (v.vt == VT_EMPTY || v.vt == VT_NULL) result = 0;
    else { VARIANT vO; VariantInit(&vO); if(SUCCEEDED(VariantChangeType(&vO,&v,0,VT_I4))) result=vO.lVal; VariantClear(&vO); }
    VariantClear(&v);
    return result;
}

double vb6_ComVtableGetDouble(void* obj, int32_t vtIndex, ...) {
    if (!obj) return 0.0;
    void** vtable = *(void***)obj;
    if (!vtable || vtIndex < 0) return 0.0;
    typedef HRESULT(__stdcall* GetVarMethod)(void*, VARIANT*);
    GetVarMethod fn = (GetVarMethod)vtable[vtIndex];
    VARIANT v; VariantInit(&v); fn(obj, &v);
    double result = 0.0;
    if (v.vt == VT_R8) result = v.dblVal;
    else if (v.vt == VT_R4) result = v.fltVal;
    else if (v.vt == VT_I4) result = (double)v.lVal;
    else if (v.vt == VT_I2) result = (double)v.iVal;
    else { VARIANT vO; VariantInit(&vO); if(SUCCEEDED(VariantChangeType(&vO,&v,0,VT_R8))) result=vO.dblVal; VariantClear(&vO); }
    VariantClear(&v);
    return result;
}

void* vb6_ComVtableGetObject(void* obj, int32_t vtIndex, ...) {
    if (!obj) return NULL;
    void** vtable = *(void***)obj;
    if (!vtable || vtIndex < 0) return NULL;
    typedef HRESULT(__stdcall* GetVarMethod)(void*, VARIANT*);
    GetVarMethod fn = (GetVarMethod)vtable[vtIndex];
    VARIANT v; VariantInit(&v); fn(obj, &v);
    void* result = NULL;
    if (v.vt == VT_DISPATCH && v.pdispVal) result = v.pdispVal;
    else if (v.vt == VT_UNKNOWN && v.punkVal) result = v.punkVal;
    if (v.vt == VT_DISPATCH || v.vt == VT_UNKNOWN) v.pdispVal = NULL;
    VariantClear(&v);
    return result;
}

void* vb6_ComVtableGetVoid(void* obj, int32_t vtIndex, ...) {
    if (!obj) return NULL;
    void** vtable = *(void***)obj;
    if (!vtable || vtIndex < 0) return NULL;
    typedef HRESULT(__stdcall* GetVarMethod)(void*, VARIANT*);
    GetVarMethod fn = (GetVarMethod)vtable[vtIndex];
    VARIANT* pv = (VARIANT*)malloc(sizeof(VARIANT));
    VariantInit(pv); fn(obj, pv);
    return (void*)pv;
}
