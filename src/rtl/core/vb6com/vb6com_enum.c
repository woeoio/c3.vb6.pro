// vb6com_enum.c - 通用枚举器 (IEnumVARIANT) 内核 + 晚绑定适配器
// 账 #308 · 第五百四十九刀 (b974): VB 侧 `NewEnumOf(Me)` 的 RTL 半边.
//
// 为什么收成一份: 生产 IEnumVARIANT 的 vtable 全仓库原先手抄了 6 份
// (collection_enum / dict / fso / memberobj / msxml / teechart), 工程类作者还得照
// VTableHandle.bas 用 CoTaskMemAlloc + CopyMemory ByVal VarPtr(...) 手工垫 7 个槽.
// 这里只写一遍: 数据源答三问 (count / get(index) / release), QI·AddRef·Release·Next·
// Skip·Reset·Clone 由内核统一实现.
//
// 调用面: VB 里写 `Set NewEnum = NewEnumOf(Me)` (内置函数, 发码见
// cgen_expr_call_builtin_pre.inc). 实参 (工程类实例) 经 cgen 既有装箱腿
// vb6_ComObject_FromBorrowedInstance(vb6_FindCoClassDesc("<类>"), ...) 变成真 IDispatch,
// 本文件按 Count / Item(i) 晚绑定拉元素 (下标 1 基, VB6 集合惯例).

#include "vb6com.h"
#include "vb6com_internal.h"
#include <stdlib.h>
#include <string.h>

// ============================================================
// 内核: 拉取式数据源
// ============================================================

typedef struct vb6_EnumSource {
    void* ctx;
    int32_t (*count)(void* ctx);                            // 总枚数; -1 = 未知 (靠 get 返 0 停)
    int32_t (*get)(void* ctx, int32_t index, VARIANT* out); // 1 = 取到 (out 已 VariantInit); 0 = 到尾
    void    (*release)(void* ctx);                          // 所有枚举器/克隆都放完时归还 ctx (可 NULL)
} vb6_EnumSource;

typedef struct vb6_EnumCore {
    LONG refCount;          // 枚举器与克隆共享这一枚
    vb6_EnumSource src;
} vb6_EnumCore;

typedef struct vb6_GenericEnum {
    IEnumVARIANTVtbl* lpVtbl;
    LONG refCount;
    vb6_EnumCore* core;
    int32_t index;
} vb6_GenericEnum;

static void vb6_EnumCore_Release(vb6_EnumCore* core) {
    if (!core) return;
    if (InterlockedDecrement(&core->refCount) == 0) {
        if (core->src.release) core->src.release(core->src.ctx);
        free(core);
    }
}

static HRESULT STDMETHODCALLTYPE ge_QueryInterface(IEnumVARIANT* pEnum, REFIID riid, void** ppv) {
    if (!ppv) return E_POINTER;
    *ppv = NULL;
    // 只认 IUnknown / IEnumVARIANT: IDispatch 的 7 槽布局与 IEnumVARIANT 不同 (Next 对
    // GetTypeInfoCount), 认了 IDispatch 就是把 Next 当地填给客户端 → AV (本文件 b974 实测过:
    // PowerShell 拿 VT_DISPATCH 的枚举器去调 GetTypeInfo 当场 AccessViolation)。
    if (IsEqualIID(riid, &IID_IUnknown) ||
        IsEqualIID(riid, &IID_IEnumVARIANT)) {
        *ppv = (void*)pEnum;
        pEnum->lpVtbl->AddRef(pEnum);
        return S_OK;
    }
    return E_NOINTERFACE;
}

static ULONG STDMETHODCALLTYPE ge_AddRef(IEnumVARIANT* pEnum) {
    return (ULONG)InterlockedIncrement(&((vb6_GenericEnum*)pEnum)->refCount);
}

static ULONG STDMETHODCALLTYPE ge_Release(IEnumVARIANT* pEnum) {
    vb6_GenericEnum* e = (vb6_GenericEnum*)pEnum;
    LONG left = InterlockedDecrement(&e->refCount);
    if (left == 0) {
        vb6_EnumCore* core = e->core;
        free(e);
        vb6_EnumCore_Release(core);
    }
    return (ULONG)left;
}

static HRESULT STDMETHODCALLTYPE ge_Next(IEnumVARIANT* pEnum, ULONG celt,
                                         VARIANT* rgVar, ULONG* pCeltFetched) {
    vb6_GenericEnum* e = (vb6_GenericEnum*)pEnum;
    ULONG got = 0;
    if (pCeltFetched) *pCeltFetched = 0;
    if (!rgVar) return E_POINTER;
    if (celt == 0) return S_OK;
    while (got < celt) {
        if (e->core->src.count) {
            int32_t n = e->core->src.count(e->core->src.ctx);
            if (n >= 0 && e->index >= n) break;
        }
        VariantInit(&rgVar[got]);
        if (!e->core->src.get(e->core->src.ctx, e->index, &rgVar[got])) {
            VariantClear(&rgVar[got]);
            break;
        }
        e->index++;
        got++;
    }
    if (pCeltFetched) *pCeltFetched = got;
    return (got == celt) ? S_OK : S_FALSE;
}

static HRESULT STDMETHODCALLTYPE ge_Skip(IEnumVARIANT* pEnum, ULONG celt) {
    vb6_GenericEnum* e = (vb6_GenericEnum*)pEnum;
    if (celt == 0) return S_OK;
    e->index += (int32_t)celt;
    if (e->core->src.count) {
        int32_t n = e->core->src.count(e->core->src.ctx);
        if (n >= 0 && e->index >= n) {
            e->index = n;
            return S_FALSE;
        }
    }
    return S_OK;
}

static HRESULT STDMETHODCALLTYPE ge_Reset(IEnumVARIANT* pEnum) {
    ((vb6_GenericEnum*)pEnum)->index = 0;
    return S_OK;
}

static HRESULT STDMETHODCALLTYPE ge_Clone(IEnumVARIANT* pEnum, IEnumVARIANT** ppEnum) {
    vb6_GenericEnum* e = (vb6_GenericEnum*)pEnum;
    vb6_GenericEnum* c;
    if (!ppEnum) return E_POINTER;
    *ppEnum = NULL;
    c = (vb6_GenericEnum*)calloc(1, sizeof(vb6_GenericEnum));
    if (!c) return E_OUTOFMEMORY;
    c->lpVtbl = e->lpVtbl;
    c->refCount = 1;
    c->core = e->core;
    c->index = e->index;
    InterlockedIncrement(&e->core->refCount);
    *ppEnum = (IEnumVARIANT*)c;
    return S_OK;
}

static IEnumVARIANTVtbl g_vb6GenericEnumVtbl = {
    ge_QueryInterface,
    ge_AddRef,
    ge_Release,
    ge_Next,
    ge_Skip,
    ge_Reset,
    ge_Clone,
};

void* vb6_EnumVariant_Create(vb6_EnumSource src) {
    vb6_EnumCore* core = (vb6_EnumCore*)calloc(1, sizeof(vb6_EnumCore));
    vb6_GenericEnum* e;
    if (!core) {
        if (src.release) src.release(src.ctx);
        return NULL;
    }
    core->refCount = 1;
    core->src = src;
    e = (vb6_GenericEnum*)calloc(1, sizeof(vb6_GenericEnum));
    if (!e) {
        vb6_EnumCore_Release(core);
        return NULL;
    }
    e->lpVtbl = &g_vb6GenericEnumVtbl;
    e->refCount = 1;
    e->core = core;
    e->index = 0;
    return (void*)e;
}

// ============================================================
// 适配器: 晚绑定集合 (IDispatch 的 Count / Item(i))
// ============================================================

typedef struct vb6_EnumDispCtx {
    IDispatch* disp;        // 持有一枚引用 (调用方交来的那枚)
    DISPID dispidCount;
    DISPID dispidItem;
    int32_t lower;          // 起始下标: VB6 集合 = 1
} vb6_EnumDispCtx;

static int32_t enum_disp_count(void* ctx) {
    vb6_EnumDispCtx* c = (vb6_EnumDispCtx*)ctx;
    DISPPARAMS dp;
    VARIANT v;
    if (c->dispidCount == DISPID_UNKNOWN) return -1;
    memset(&dp, 0, sizeof(dp));
    VariantInit(&v);
    if (FAILED(c->disp->lpVtbl->Invoke(c->disp, c->dispidCount, &IID_NULL, LOCALE_USER_DEFAULT,
                                       DISPATCH_PROPERTYGET, &dp, &v, NULL, NULL))) {
        return -1;
    }
    if (FAILED(VariantChangeType(&v, &v, 0, VT_I4))) {
        VariantClear(&v);
        return -1;
    }
    {
        int32_t n = v.lVal;
        VariantClear(&v);
        return n < 0 ? -1 : n;
    }
}

static int32_t enum_disp_get(void* ctx, int32_t index, VARIANT* out) {
    vb6_EnumDispCtx* c = (vb6_EnumDispCtx*)ctx;
    DISPPARAMS dp;
    VARIANT arg;
    HRESULT hr;
    if (c->dispidItem == DISPID_UNKNOWN) return 0;
    memset(&dp, 0, sizeof(dp));
    VariantInit(&arg);
    arg.vt = VT_I4;
    arg.lVal = (LONG)(c->lower + index);
    dp.rgvarg = &arg;
    dp.cArgs = 1;
    VariantInit(out);
    hr = c->disp->lpVtbl->Invoke(c->disp, c->dispidItem, &IID_NULL, LOCALE_USER_DEFAULT,
                                 DISPATCH_PROPERTYGET | DISPATCH_METHOD, &dp, out, NULL, NULL);
    if (FAILED(hr)) {
        VariantClear(out);
        return 0;
    }
    if (out->vt == VT_EMPTY) return 0;
    return 1;
}

static void enum_disp_release(void* ctx) {
    vb6_EnumDispCtx* c = (vb6_EnumDispCtx*)ctx;
    if (!c) return;
    if (c->disp) c->disp->lpVtbl->Release(c->disp);
    free(c);
}

// 接管调用方交来的一枚 IDispatch 引用 (所有权转移给枚举器).
void* vb6_EnumVariant_FromDispatchOwned(void* pdispOwned) {
    IDispatch* d = (IDispatch*)pdispOwned;
    vb6_EnumDispCtx* ctx;
    LPOLESTR names[1];
    vb6_EnumSource src;
    if (!d) return NULL;
    ctx = (vb6_EnumDispCtx*)calloc(1, sizeof(vb6_EnumDispCtx));
    if (!ctx) {
        d->lpVtbl->Release(d);
        return NULL;
    }
    ctx->disp = d;
    ctx->dispidCount = DISPID_UNKNOWN;
    ctx->dispidItem = DISPID_UNKNOWN;
    ctx->lower = 1;
    names[0] = (LPOLESTR)L"Count";
    if (FAILED(d->lpVtbl->GetIDsOfNames(d, &IID_NULL, names, 1, LOCALE_USER_DEFAULT,
                                        &ctx->dispidCount))) {
        ctx->dispidCount = DISPID_UNKNOWN;
    }
    names[0] = (LPOLESTR)L"Item";
    if (FAILED(d->lpVtbl->GetIDsOfNames(d, &IID_NULL, names, 1, LOCALE_USER_DEFAULT,
                                        &ctx->dispidItem))) {
        ctx->dispidItem = DISPID_UNKNOWN;
    }
    src.ctx = ctx;
    src.count = enum_disp_count;
    src.get = enum_disp_get;
    src.release = enum_disp_release;
    return vb6_EnumVariant_Create(src);
}
