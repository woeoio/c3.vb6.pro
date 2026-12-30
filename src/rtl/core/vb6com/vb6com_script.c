// vb6com_script.c - native "MSScriptControl.ScriptControl" over QuickJS (b973)
//
// Replaces the 32-bit-only msscript.ocx: CreateObject("MSScriptControl.ScriptControl")
// and `New MSScriptControl.ScriptControl` map to this raw IDispatch object on both
// x86 and x64.  The Language property is accepted but ignored: every script runs on
// QuickJS as modern JavaScript (ES2025).  Behavioural differences vs the real
// ScriptControl are listed in ai/117.
//
// Surface implemented (ids match the msscript.ocx typelib):
//   IScriptControl : Language, State, SitehWnd, Timeout, AllowUI, UseSafeSubset,
//                    Modules, Error, CodeObject, Procedures,
//                    AddCode, Eval, ExecuteStatement, Run, AddObject, Reset, _AboutBox
//   IScriptError   : Number, Source, Description, HelpFile, HelpContext, Text,
//                    Line, Column, Clear
//   IScriptModuleCollection / IScriptModule (one "Global" module),
//   IScriptProcedureCollection / IScriptProcedure.
//
// Not implemented yet: _NewEnum (For Each over Procedures/Modules), Modules.Add,
// events (Error/Timeout sinks).

#include "vb6com.h"
#include "vb6com_internal.h"
#include "quickjs.h"

#include <stdlib.h>
#include <string.h>
#include <wchar.h>
#include <stdint.h>

extern void vb6_RaiseError(int32_t errNum, void* description);

/* ------------------------------------------------------------------ */
/* DISPIDs (ai/117 section 2)                                          */
/* ------------------------------------------------------------------ */
#define SC_DID_LANGUAGE       1500
#define SC_DID_STATE          1501
#define SC_DID_SITEHWND       1502
#define SC_DID_TIMEOUT        1503
#define SC_DID_ALLOWUI        1504
#define SC_DID_SAFESUBSET     1505
#define SC_DID_MODULES        1506
#define SC_DID_ERROR          1507
#define SC_DID_CODEOBJECT     1000
#define SC_DID_PROCEDURES     1001
#define SC_DID_ADDCODE        2000
#define SC_DID_EVAL           2001
#define SC_DID_EXECSTMT       2002
#define SC_DID_RUN            2003
#define SC_DID_ADDOBJECT      2500
#define SC_DID_RESET          2501
#define SC_DID_ABOUTBOX       (-552)

/* IScriptError */
#define SC_ERR_NUMBER         201
#define SC_ERR_SOURCE         202
#define SC_ERR_DESCRIPTION    203
#define SC_ERR_HELPFILE       204
#define SC_ERR_HELPCONTEXT    205
#define SC_ERR_TEXT           (-517)
#define SC_ERR_LINE           206
#define SC_ERR_COLUMN         (-529)
#define SC_ERR_CLEAR          208

/* IScriptModule / collection */
#define SC_MOD_NAME           0
#define SC_MOD_CODEOBJECT     1000
#define SC_MOD_PROCEDURES     1001
/* collections: Item (default -> DISPID_VALUE=0), Count 1, Add 2, _NewEnum -4 */
#define SC_MODS_ADD           2

/* IScriptProcedure */
#define SC_PROC_NAME          0
#define SC_PROC_NUMARGS       100
#define SC_PROC_HASRET        101

/* generic script error number raised to VB (application-defined range) */
#define SC_ERRNUM             1000

/* ------------------------------------------------------------------ */
/* small helpers                                                       */
/* ------------------------------------------------------------------ */
static wchar_t* scUtf8ToWideAlloc(const char* s) {
    int n;
    wchar_t* out;
    if (!s) return NULL;
    n = MultiByteToWideChar(CP_UTF8, 0, s, -1, NULL, 0);
    if (n <= 0) { out = (wchar_t*)calloc(1, sizeof(wchar_t)); return out; }
    out = (wchar_t*)malloc(sizeof(wchar_t) * (size_t)n);
    if (!out) return NULL;
    MultiByteToWideChar(CP_UTF8, 0, s, -1, out, n);
    return out;
}

static char* scWideToUtf8Alloc(const wchar_t* w) {
    int n;
    char* out;
    if (!w) w = L"";
    n = WideCharToMultiByte(CP_UTF8, 0, w, -1, NULL, 0, NULL, NULL);
    if (n <= 0) { out = (char*)calloc(1, 1); return out; }
    out = (char*)malloc((size_t)n);
    if (!out) return NULL;
    WideCharToMultiByte(CP_UTF8, 0, w, -1, out, n, NULL, NULL);
    return out;
}

static BSTR scBstrFromWide(const wchar_t* w) { return SysAllocString(w ? w : L""); }

/* deref VT_BYREF|VT_VARIANT chains */
static VARIANT* scUnref(VARIANT* v) {
    int guard = 0;
    while (v && guard++ < 4 && (V_VT(v) & VT_BYREF)) {
        if (V_VT(v) == (VT_VARIANT | VT_BYREF) && V_VARIANTREF(v)) { v = V_VARIANTREF(v); continue; }
        break;
    }
    return v;
}

/* BSTR from any variant (caller frees) */
static BSTR scVarToBstr(VARIANT* v) {
    v = scUnref(v);
    if (!v) return SysAllocString(L"");
    if (V_VT(v) == VT_BSTR) return SysAllocString(V_BSTR(v) ? V_BSTR(v) : L"");
    if (V_VT(v) == (VT_BSTR | VT_BYREF) && V_BSTRREF(v)) return SysAllocString(*V_BSTRREF(v) ? *V_BSTRREF(v) : L"");
    if (V_VT(v) == VT_EMPTY || V_VT(v) == VT_NULL) return SysAllocString(L"");
    {
        VARIANT t;
        VariantInit(&t);
        if (SUCCEEDED(vb6_ComChangeType(&t, v, VT_BSTR)) && V_VT(&t) == VT_BSTR) {
            BSTR b = V_BSTR(&t);
            V_VT(&t) = VT_EMPTY;   /* take ownership */
            return b;
        }
        return SysAllocString(L"");
    }
}

/* long from any variant */
static LONG scVarToLong(VARIANT* v, LONG dflt) {
    v = scUnref(v);
    if (!v) return dflt;
    {
        VARIANT t;
        LONG r = dflt;
        VariantInit(&t);
        if (SUCCEEDED(vb6_ComChangeType(&t, v, VT_I4))) { r = V_I4(&t); VariantClear(&t); return r; }
        if (V_VT(v) == VT_BOOL) return (V_BOOL(v) != 0) ? 1 : 0;
        if (V_VT(v) == (VT_I2 | VT_BYREF)) return *V_I2REF(v);
        if (V_VT(v) == (VT_I4 | VT_BYREF)) return *V_I4REF(v);
        if (V_VT(v) == (VT_BOOL | VT_BYREF)) return (*V_BOOLREF(v) != 0) ? 1 : 0;
        return dflt;
    }
}

static int scVarToBool(VARIANT* v, int dflt) {
    v = scUnref(v);
    if (!v) return dflt;
    if (V_VT(v) == VT_BOOL) return (V_BOOL(v) != 0);
    if (V_VT(v) == (VT_BOOL | VT_BYREF)) return (*V_BOOLREF(v) != 0);
    return scVarToLong(v, dflt ? 1 : 0) != 0;
}

/* positional arg n (0-based, declared order) of a DISPPARAMS */
static VARIANT* scArg(DISPPARAMS* dp, UINT n) {
    if (!dp || dp->cArgs <= n) return NULL;
    return &dp->rgvarg[dp->cArgs - 1 - n];
}

static int scTraceOn(void) {
    static int on = -1;
    if (on < 0) on = (GetEnvironmentVariableW(L"C3_SC_TRACE", NULL, 0) > 0) ? 1 : 0;
    return on;
}
#define SC_TRACE(...) do { if (scTraceOn()) { fwprintf(stderr, L"[C3_SC] " __VA_ARGS__); fflush(stderr); } } while (0)

/* ------------------------------------------------------------------ */
/* objects                                                             */
/* ------------------------------------------------------------------ */
/* objects                                                             */
/* ------------------------------------------------------------------ */
typedef struct ScScript ScScript;

typedef struct ScHostWrap {
    IDispatch* disp;
} ScHostWrap;

struct ScScript {
    const IDispatchVtbl* lpVtbl;
    LONG ref;
    JSRuntime* rt;
    JSContext* ctx;
    int inited;

    BSTR lang;
    LONG state;
    LONG siteHwnd;
    LONG timeout;            /* ms; 0 = no timeout */
    int allowUI;
    int useSafeSubset;

    /* last error (IScriptError) */
    int32_t errNum;
    BSTR errSource, errDesc, errHelp, errText;
    LONG errHelpCtx, errLine, errCol;

    /* AddObject host wrappers */
    ScHostWrap** hosts;
    int nhosts, capHosts;

    /* global names that existed before any user code ran (built-ins) */
    wchar_t** builtinNames;
    int nBuiltin;

    /* lazy JS helper: factory(bridge) -> Proxy */
    JSValue proxyFactory;
    int proxyFactoryOk;

    /* timeout bookkeeping */
    ULONGLONG deadline;
    int timedOut;
};

typedef struct ScErr   { const IDispatchVtbl* lpVtbl; LONG ref; ScScript* owner; } ScErr;
typedef struct ScProcs { const IDispatchVtbl* lpVtbl; LONG ref; ScScript* owner; } ScProcs;
typedef struct ScProc  { const IDispatchVtbl* lpVtbl; LONG ref; BSTR name; LONG nargs; int hasret; } ScProc;
typedef struct ScMods  { const IDispatchVtbl* lpVtbl; LONG ref; ScScript* owner; } ScMods;
typedef struct ScMod   { const IDispatchVtbl* lpVtbl; LONG ref; ScScript* owner; BSTR name; } ScMod;
typedef struct ScCode  { const IDispatchVtbl* lpVtbl; LONG ref; ScScript* owner; } ScCode;

static const IDispatchVtbl g_scScriptVtbl;
static const IDispatchVtbl g_scErrVtbl;
static const IDispatchVtbl g_scProcsVtbl;
static const IDispatchVtbl g_scProcVtbl;
static const IDispatchVtbl g_scModsVtbl;
static const IDispatchVtbl g_scModVtbl;
static const IDispatchVtbl g_scCodeVtbl;

static void scScriptRelease(ScScript* s);

static HRESULT STDMETHODCALLTYPE scQI(void* p, REFIID riid, void** ppv) {
    if (!ppv) return E_POINTER;
    *ppv = NULL;
    if (IsEqualIID(riid, &IID_IUnknown) || IsEqualIID(riid, &IID_IDispatch)) {
        const IDispatchVtbl* vt = *(const IDispatchVtbl* const*)p;
        *ppv = p;
        vt->AddRef((IDispatch*)p);
        return S_OK;
    }
    return E_NOINTERFACE;
}
static HRESULT STDAPICALLTYPE scGetTypeInfoCount0(IDispatch* p, UINT* n) { (void)p; if (n) *n = 0; return S_OK; }
static HRESULT STDAPICALLTYPE scGetTypeInfo0(IDispatch* p, UINT a, LCID b, ITypeInfo** c) {
    (void)p; (void)a; (void)b; if (c) *c = NULL; return E_NOTIMPL;
}

/* ------------------------------------------------------------------ */
/* error state                                                         */
/* ------------------------------------------------------------------ */
static void scClearError(ScScript* s) {
    if (s->errSource) { SysFreeString(s->errSource); s->errSource = NULL; }
    if (s->errDesc)   { SysFreeString(s->errDesc);   s->errDesc = NULL; }
    if (s->errHelp)   { SysFreeString(s->errHelp);   s->errHelp = NULL; }
    if (s->errText)   { SysFreeString(s->errText);   s->errText = NULL; }
    s->errNum = 0; s->errHelpCtx = 0; s->errLine = 0; s->errCol = 0;
}

static void scSetError(ScScript* s, int32_t num, const wchar_t* source, const wchar_t* desc, LONG line, LONG col) {
    scClearError(s);
    s->errNum = num;
    s->errSource = source ? SysAllocString(source) : NULL;
    s->errDesc = SysAllocString(desc ? desc : L"");
    s->errLine = line;
    s->errCol = col;
}

/* consume the pending JS exception: fill the error state and build EXCEPINFO */
static HRESULT scJsError(ScScript* s, EXCEPINFO* ei) {
    JSValue exc = JS_GetException(s->ctx);
    const char* utf = NULL;
    wchar_t* wdesc = NULL;
    LONG line = 0;
    if (JS_IsError(exc)) {
        JSValue stk = JS_GetPropertyStr(s->ctx, exc, "stack");
        if (!JS_IsUndefined(stk) && !JS_IsNull(stk)) {
            const char* ss = JS_ToCString(s->ctx, stk);
            if (ss) {
                const char* p = strstr(ss, "<script>:");
                if (p) line = (LONG)atoi(p + 9);
                JS_FreeCString(s->ctx, ss);
            }
        }
        JS_FreeValue(s->ctx, stk);
    }
    utf = JS_ToCString(s->ctx, exc);
    if (utf) { wdesc = scUtf8ToWideAlloc(utf); JS_FreeCString(s->ctx, utf); }
    if (!wdesc) { wdesc = (wchar_t*)calloc(16, sizeof(wchar_t)); wcscpy(wdesc, L"script error"); }
    JS_FreeValue(s->ctx, exc);

    scSetError(s, SC_ERRNUM, L"QuickJS", wdesc, line, line ? 1 : 0);
    {
        wchar_t msg[1024];
        swprintf(msg, sizeof(msg) / sizeof(msg[0]), L"%ls (line %ld)", wdesc, (long)line);
        free(wdesc);
        return vb6_ComFailExcep(ei, SC_ERRNUM, msg, L"script error");
    }
}

/* ------------------------------------------------------------------ */
/* QuickJS runtime                                                     */
/* ------------------------------------------------------------------ */
static int scInterrupt(JSContext* ctx, void* opaque) {
    ScScript* s = (ScScript*)opaque;
    (void)ctx;
    if (s->deadline != 0 && GetTickCount64() > s->deadline) { s->timedOut = 1; return 1; }
    return 0;
}

static int scIsBuiltinName(ScScript* s, const wchar_t* name) {
    int i;
    for (i = 0; i < s->nBuiltin; i++) {
        if (s->builtinNames[i] && wcscmp(s->builtinNames[i], name) == 0) return 1;
    }
    return 0;
}

static int scSnapshotBuiltins(ScScript* s) {
    JSValue global = JS_GetGlobalObject(s->ctx);
    JSPropertyEnum* tab = NULL;
    uint32_t len = 0, i;
    if (JS_GetOwnPropertyNames(s->ctx, &tab, &len, global, JS_GPN_STRING_MASK) < 0) { JS_FreeValue(s->ctx, global); return 0; }
    if (len > 0) {
        s->builtinNames = (wchar_t**)calloc(len, sizeof(wchar_t*));
        if (!s->builtinNames) { JS_FreePropertyEnum(s->ctx, tab, len); JS_FreeValue(s->ctx, global); return 0; }
        for (i = 0; i < len; i++) {
            const char* nm = JS_AtomToCString(s->ctx, tab[i].atom);
            if (nm) { s->builtinNames[s->nBuiltin++] = scUtf8ToWideAlloc(nm); JS_FreeCString(s->ctx, nm); }
        }
    }
    JS_FreePropertyEnum(s->ctx, tab, len);
    JS_FreeValue(s->ctx, global);
    return 1;
}

static void scFreeHosts(ScScript* s) {
    int i;
    for (i = 0; i < s->nhosts; i++) {
        if (s->hosts[i]) {
            if (s->hosts[i]->disp) s->hosts[i]->disp->lpVtbl->Release(s->hosts[i]->disp);
            free(s->hosts[i]);
        }
    }
    free(s->hosts); s->hosts = NULL; s->nhosts = 0; s->capHosts = 0;
}

static void scFreeEngine(ScScript* s) {
    scFreeHosts(s);
    if (s->proxyFactoryOk) {
        if (s->ctx) JS_FreeValue(s->ctx, s->proxyFactory);
        s->proxyFactoryOk = 0;
    }
    if (s->ctx) { JS_FreeContext(s->ctx); s->ctx = NULL; }
    if (s->rt) { JS_FreeRuntime(s->rt); s->rt = NULL; }
    {
        int i;
        for (i = 0; i < s->nBuiltin; i++) free(s->builtinNames[i]);
        free(s->builtinNames); s->builtinNames = NULL; s->nBuiltin = 0;
    }
    s->inited = 0;
}

static int scEnsure(ScScript* s) {
    if (s->inited) return 1;
    s->rt = JS_NewRuntime();
    if (!s->rt) return 0;
    s->ctx = JS_NewContext(s->rt);
    if (!s->ctx) { JS_FreeRuntime(s->rt); s->rt = NULL; return 0; }
    JS_SetInterruptHandler(s->rt, scInterrupt, s);
    s->inited = 1;
    if (!scSnapshotBuiltins(s)) { scFreeEngine(s); return 0; }
    return 1;
}

/* evaluate wide source in global scope (caller frees / checks exception) */
static JSValue scEvalWide(ScScript* s, const wchar_t* code) {
    char* u = scWideToUtf8Alloc(code);
    JSValue r;
    if (!u) return JS_EXCEPTION;
    s->deadline = (s->timeout > 0) ? (GetTickCount64() + (ULONGLONG)s->timeout) : 0;
    s->timedOut = 0;
    r = JS_Eval(s->ctx, u, strlen(u), "<script>", JS_EVAL_TYPE_GLOBAL);
    free(u);
    s->deadline = 0;
    return r;
}

/* ------------------------------------------------------------------ */
/* VARIANT <-> JSValue                                                 */
/* ------------------------------------------------------------------ */
static JSValue scWrapDispatch(ScScript* s, IDispatch* disp);

static JSValue scVarToJs(ScScript* s, VARIANT* v) {
    JSContext* ctx = s->ctx;
    if (!v) return JS_UNDEFINED;
    if (V_VT(v) & VT_BYREF) {
        VARTYPE t = V_VT(v);
        if (t == (VT_VARIANT | VT_BYREF)) return scVarToJs(s, V_VARIANTREF(v));
        if (t == (VT_I2 | VT_BYREF))  return JS_NewInt32(ctx, (int32_t)*V_I2REF(v));
        if (t == (VT_I4 | VT_BYREF))  return JS_NewInt32(ctx, (int32_t)*V_I4REF(v));
        if (t == (VT_R8 | VT_BYREF))  return JS_NewFloat64(ctx, (double)*V_R8REF(v));
        if (t == (VT_R4 | VT_BYREF))  return JS_NewFloat64(ctx, (double)*V_R4REF(v));
        if (t == (VT_BOOL | VT_BYREF)) return JS_NewBool(ctx, *V_BOOLREF(v) != 0);
        if (t == (VT_BSTR | VT_BYREF) && V_BSTRREF(v)) {
            char* u = scWideToUtf8Alloc(*V_BSTRREF(v));
            JSValue r = JS_NewString(ctx, u ? u : "");
            free(u); return r;
        }
        return JS_UNDEFINED;
    }
    switch (V_VT(v)) {
        case VT_EMPTY: return JS_UNDEFINED;
        case VT_NULL:  return JS_NULL;
        case VT_I1:  case VT_UI1: case VT_I2: case VT_UI2: case VT_I4: case VT_INT:
            return JS_NewInt32(ctx, (int32_t)V_I4(v));
        case VT_UI4: case VT_UINT:
            return JS_NewUint32(ctx, (uint32_t)V_UI4(v));
        case VT_I8:   return JS_NewInt64(ctx, (int64_t)V_I8(v));
        case VT_UI8:  return JS_NewFloat64(ctx, (double)V_UI8(v));
        case VT_R4:   return JS_NewFloat64(ctx, (double)V_R4(v));
        case VT_R8:   return JS_NewFloat64(ctx, V_R8(v));
        case VT_DATE: return JS_NewFloat64(ctx, V_DATE(v));
        case VT_BOOL: return JS_NewBool(ctx, V_BOOL(v) != 0);
        case VT_BSTR: {
            char* u = scWideToUtf8Alloc(V_BSTR(v) ? V_BSTR(v) : L"");
            JSValue r = JS_NewString(ctx, u ? u : "");
            free(u); return r;
        }
        case VT_DISPATCH: return scWrapDispatch(s, V_DISPATCH(v));
        case VT_UNKNOWN:  return JS_UNDEFINED;
        default: break;
    }
    if (V_VT(v) == (VT_ARRAY | VT_VARIANT) && V_ARRAY(v)) {
        SAFEARRAY* psa = V_ARRAY(v);
        LONG lo = 0, hi = -1, i;
        JSValue arr = JS_NewArray(ctx);
        if (SafeArrayGetLBound(psa, 1, &lo) != S_OK || SafeArrayGetUBound(psa, 1, &hi) != S_OK) return arr;
        for (i = lo; i <= hi; i++) {
            VARIANT elem;
            VariantInit(&elem);
            if (SUCCEEDED(SafeArrayGetElement(psa, &i, &elem))) {
                JS_SetPropertyUint32(ctx, arr, (uint32_t)(i - lo), scVarToJs(s, &elem));
                VariantClear(&elem);
            } else {
                JS_SetPropertyUint32(ctx, arr, (uint32_t)(i - lo), JS_UNDEFINED);
            }
        }
        return arr;
    }
    /* fallback: convert to string */
    {
        BSTR b = scVarToBstr(v);
        char* u = scWideToUtf8Alloc(b ? b : L"");
        JSValue r = JS_NewString(ctx, u ? u : "");
        if (b) SysFreeString(b);
        free(u); return r;
    }
}

static void scJsToVar(ScScript* s, JSValue v, VARIANT* out) {
    JSContext* ctx = s->ctx;
    VariantInit(out);
    if (JS_IsUndefined(v)) { V_VT(out) = VT_EMPTY; return; }
    if (JS_IsNull(v))      { V_VT(out) = VT_NULL;  return; }
    if (JS_IsBool(v))      { V_VT(out) = VT_BOOL; V_BOOL(out) = JS_ToBool(ctx, v) ? VARIANT_TRUE : VARIANT_FALSE; return; }
    if (JS_IsNumber(v)) {
        double d = 0; int32_t i = 0;
        JS_ToFloat64(ctx, &d, v);
        if (JS_ToInt32(ctx, &i, v) == 0 && (double)i == d) { V_VT(out) = VT_I4; V_I4(out) = i; }
        else { V_VT(out) = VT_R8; V_R8(out) = d; }
        return;
    }
    if (JS_IsString(v)) {
        const char* u = JS_ToCString(ctx, v);
        if (u) { wchar_t* w = scUtf8ToWideAlloc(u); JS_FreeCString(ctx, u);
                 V_VT(out) = VT_BSTR; V_BSTR(out) = SysAllocString(w ? w : L""); free(w); }
        else { JS_FreeValue(ctx, JS_GetException(ctx)); V_VT(out) = VT_EMPTY; }
        return;
    }
    /* object / symbol / bigint: stringify via ToString (fallback) */
    {
        const char* u = JS_ToCString(ctx, v);
        if (u) { wchar_t* w = scUtf8ToWideAlloc(u); JS_FreeCString(ctx, u);
                 V_VT(out) = VT_BSTR; V_BSTR(out) = SysAllocString(w ? w : L""); free(w); }
        else { JS_FreeValue(ctx, JS_GetException(ctx)); V_VT(out) = VT_EMPTY; }
    }
}

/* ------------------------------------------------------------------ */
/* host dispatch wrapper (AddObject) via JS Proxy                      */
/* ------------------------------------------------------------------ */
static int scEnsureProxyFactory(ScScript* s) {
    static const char* SRC =
        "(function(b){var f=function(){};return new Proxy(f,{"
        "apply:function(t,th,a){return b.a(a);},"
        "get:function(t,k){if(typeof k!=='string')return undefined;"
        "if(Object.prototype.hasOwnProperty.call(t,k))return t[k];return b.g(k);},"
        "set:function(t,k,v){if(typeof k==='string'&&!Object.prototype.hasOwnProperty.call(t,k)){b.s(k,v);return true;}"
        "t[k]=v;return true;}"
        "});})";
    JSValue f;
    if (s->proxyFactoryOk) return 1;
    f = JS_Eval(s->ctx, SRC, strlen(SRC), "<proxyfactory>", JS_EVAL_TYPE_GLOBAL);
    if (JS_IsException(f)) { JS_FreeValue(s->ctx, JS_GetException(s->ctx)); return 0; }
    s->proxyFactory = f;
    s->proxyFactoryOk = 1;
    return 1;
}

static JSValue scHostInvoke(ScScript* s, IDispatch* disp, DISPID did, WORD flags,
                            VARIANT* args, int nargs, int namedPut) {
    JSContext* ctx = s->ctx;
    VARIANT* rg = NULL;
    int i;
    EXCEPINFO ei;
    DISPPARAMS dp;
    DISPID namedDisp = DISPID_PROPERTYPUT;
    VARIANT res;
    HRESULT hr;
    UINT argErr = 0;

    memset(&ei, 0, sizeof(ei));
    VariantInit(&res);
    if (nargs > 0) {
        rg = (VARIANT*)calloc((size_t)nargs, sizeof(VARIANT));
        if (!rg) return JS_UNDEFINED;
        for (i = 0; i < nargs; i++) rg[i] = args[nargs - 1 - i];  /* reversed for IDispatch */
    }
    dp.rgvarg = rg;
    dp.rgdispidNamedArgs = namedPut ? &namedDisp : NULL;
    dp.cArgs = (UINT)nargs;
    dp.cNamedArgs = namedPut ? 1 : 0;

    hr = disp->lpVtbl->Invoke(disp, did, &IID_NULL, LOCALE_USER_DEFAULT, flags,
                              &dp, &res, &ei, &argErr);
    SC_TRACE(L"hostInvoke did=%ld flags=0x%x nargs=%d hr=0x%08lX vt=%d\n", (long)did, (unsigned)flags, nargs, (unsigned long)hr, (int)V_VT(&res));

    free(rg);
    if (FAILED(hr)) {
        wchar_t msg[512];
        if (ei.bstrDescription) {
            swprintf(msg, sizeof(msg) / sizeof(msg[0]), L"host error: %ls", ei.bstrDescription);
            SysFreeString(ei.bstrDescription);
        } else {
            swprintf(msg, sizeof(msg) / sizeof(msg[0]), L"host call failed (hr=0x%08X)", (unsigned)hr);
        }
        if (ei.bstrSource) SysFreeString(ei.bstrSource);
        if (ei.bstrHelpFile) SysFreeString(ei.bstrHelpFile);
        {
            char* u = scWideToUtf8Alloc(msg);
            JS_ThrowTypeError(ctx, "%s", u ? u : "host call failed");
            free(u);
        }
        return JS_EXCEPTION;
    }
    {
        JSValue r = scVarToJs(s, &res);
        VariantClear(&res);
        return r;
    }
}

static JSValue scHostCall(JSContext* ctx, JSValueConst this_val, int argc, JSValueConst* argv,
                          int magic, JSValue* func_data);

static JSValue scHostGet2(JSContext* ctx, JSValueConst this_val, int argc, JSValueConst* argv,
                          int magic, JSValue* func_data) {
    /* like scHostGet but when member is not a value, return a callable holding the name */
    int32_t id = 0; int64_t sp = 0;
    ScScript* s; ScHostWrap* hw; const char* nm; wchar_t* wname; HRESULT hr;
    DISPID did = 0;
    (void)this_val; (void)magic;
    if (argc < 1) return JS_UNDEFINED;
    JS_ToInt32(ctx, &id, func_data[0]);
    JS_ToInt64(ctx, &sp, func_data[1]);
    s = (ScScript*)(intptr_t)sp;
    if (!s || id < 0 || id >= s->nhosts) return JS_UNDEFINED;
    hw = s->hosts[id];
    if (!hw || !hw->disp) return JS_UNDEFINED;
    nm = JS_ToCString(ctx, argv[0]);
    if (!nm) return JS_UNDEFINED;
    wname = scUtf8ToWideAlloc(nm);
    JS_FreeCString(ctx, nm);

    {
        OLECHAR* names[1];
        names[0] = wname;
        hr = hw->disp->lpVtbl->GetIDsOfNames(hw->disp, &IID_NULL, names, 1, LOCALE_USER_DEFAULT, &did);
    }
    if (FAILED(hr)) { free(wname); return JS_UNDEFINED; }

    {
        JSValue r = scHostInvoke(s, hw->disp, did, DISPATCH_PROPERTYGET, NULL, 0, 0);
        if (!JS_IsException(r)) { SC_TRACE(L"get2 '%ls' -> value\n", wname); free(wname); return r; }
        JS_FreeValue(ctx, JS_GetException(ctx));
        SC_TRACE(L"get2 '%ls' -> function\n", wname);
    }
    {
        JSValue data[3];
        char* u = scWideToUtf8Alloc(wname);
        int64_t sp2 = (int64_t)(intptr_t)s;
        data[0] = JS_NewInt32(ctx, id);
        data[1] = JS_NewInt64(ctx, sp2);
        data[2] = JS_NewString(ctx, u ? u : "");
        free(u);
        {
            JSValue fn = JS_NewCFunctionData(ctx, scHostCall, 0, 0, 3, data);
            JS_FreeValue(ctx, data[0]);
            JS_FreeValue(ctx, data[1]);
            JS_FreeValue(ctx, data[2]);
            free(wname);
            return fn;
        }
    }
}

static JSValue scHostDefault(JSContext* ctx, JSValueConst this_val, int argc, JSValueConst* argv,
                             int magic, JSValue* func_data) {
    int32_t id = 0; int64_t sp = 0;
    ScScript* s; ScHostWrap* hw;
    JSValue arr; int32_t n = 0, i;
    VARIANT* vars = NULL;
    JSValue out;
    (void)this_val; (void)magic;
    if (argc < 1) return JS_UNDEFINED;
    JS_ToInt32(ctx, &id, func_data[0]);
    JS_ToInt64(ctx, &sp, func_data[1]);
    s = (ScScript*)(intptr_t)sp;
    if (!s || id < 0 || id >= s->nhosts) return JS_UNDEFINED;
    hw = s->hosts[id];
    if (!hw || !hw->disp) return JS_UNDEFINED;
    arr = argv[0];
    {
        JSValue ln = JS_GetPropertyStr(ctx, arr, "length");
        JS_ToInt32(ctx, &n, ln);
        JS_FreeValue(ctx, ln);
    }
    if (n < 0) n = 0;
    if (n > 0) vars = (VARIANT*)calloc((size_t)n, sizeof(VARIANT));
    for (i = 0; i < n; i++) {
        JSValue ev = JS_GetPropertyUint32(ctx, arr, (uint32_t)i);
        VariantInit(&vars[i]);
        if (JS_IsString(ev)) {
            const char* u = JS_ToCString(ctx, ev);
            wchar_t* w = scUtf8ToWideAlloc(u ? u : "");
            V_VT(&vars[i]) = VT_BSTR; V_BSTR(&vars[i]) = SysAllocString(w ? w : L"");
            if (u) JS_FreeCString(ctx, u);
            free(w);
        } else if (JS_IsBool(ev)) {
            V_VT(&vars[i]) = VT_BOOL; V_BOOL(&vars[i]) = JS_ToBool(ctx, ev) ? VARIANT_TRUE : VARIANT_FALSE;
        } else if (JS_IsNumber(ev)) {
            double d = 0; int32_t k = 0;
            JS_ToFloat64(ctx, &d, ev);
            if (JS_ToInt32(ctx, &k, ev) == 0 && (double)k == d) { V_VT(&vars[i]) = VT_I4; V_I4(&vars[i]) = k; }
            else { V_VT(&vars[i]) = VT_R8; V_R8(&vars[i]) = d; }
        } else {
            V_VT(&vars[i]) = VT_EMPTY;
        }
        JS_FreeValue(ctx, ev);
    }
    out = scHostInvoke(s, hw->disp, DISPID_VALUE, DISPATCH_METHOD | DISPATCH_PROPERTYGET, vars, n, 0);
    for (i = 0; i < n; i++) VariantClear(&vars[i]);
    free(vars);
    return out;
}

static JSValue scHostSet(JSContext* ctx, JSValueConst this_val, int argc, JSValueConst* argv,
                         int magic, JSValue* func_data) {
    int32_t id = 0; int64_t sp = 0;
    ScScript* s; ScHostWrap* hw; const char* nm; wchar_t* wname; HRESULT hr;
    DISPID did = 0;
    (void)this_val; (void)magic;
    if (argc < 2) return JS_UNDEFINED;
    JS_ToInt32(ctx, &id, func_data[0]);
    JS_ToInt64(ctx, &sp, func_data[1]);
    s = (ScScript*)(intptr_t)sp;
    if (!s || id < 0 || id >= s->nhosts) return JS_UNDEFINED;
    hw = s->hosts[id];
    if (!hw || !hw->disp) return JS_UNDEFINED;
    nm = JS_ToCString(ctx, argv[0]);
    if (!nm) return JS_UNDEFINED;
    wname = scUtf8ToWideAlloc(nm);
    JS_FreeCString(ctx, nm);
    {
        OLECHAR* names[1];
        names[0] = wname;
        hr = hw->disp->lpVtbl->GetIDsOfNames(hw->disp, &IID_NULL, names, 1, LOCALE_USER_DEFAULT, &did);
    }
    free(wname);
    if (FAILED(hr)) return JS_UNDEFINED;
    {
        /* put: JS value -> VARIANT (use scVarToJs reversed by temporary: strings are common) */
        VARIANT v;
        VariantInit(&v);
        if (JS_IsString(argv[1])) {
            const char* u = JS_ToCString(ctx, argv[1]);
            wchar_t* w = scUtf8ToWideAlloc(u ? u : "");
            V_VT(&v) = VT_BSTR; V_BSTR(&v) = SysAllocString(w ? w : L"");
            if (u) JS_FreeCString(ctx, u);
            free(w);
        } else if (JS_IsBool(argv[1])) {
            V_VT(&v) = VT_BOOL; V_BOOL(&v) = JS_ToBool(ctx, argv[1]) ? VARIANT_TRUE : VARIANT_FALSE;
        } else if (JS_IsNumber(argv[1])) {
            double d = 0; int32_t i = 0;
            JS_ToFloat64(ctx, &d, argv[1]);
            if (JS_ToInt32(ctx, &i, argv[1]) == 0 && (double)i == d) { V_VT(&v) = VT_I4; V_I4(&v) = i; }
            else { V_VT(&v) = VT_R8; V_R8(&v) = d; }
        } else if (JS_IsNull(argv[1]) || JS_IsUndefined(argv[1])) {
            V_VT(&v) = VT_EMPTY;
        } else {
            V_VT(&v) = VT_EMPTY;
        }
        {
            JSValue r = scHostInvoke(s, hw->disp, did, DISPATCH_PROPERTYPUT, &v, 1, 1);
            VariantClear(&v);
            if (JS_IsException(r)) {
                JS_FreeValue(ctx, JS_GetException(ctx));
            } else {
                JS_FreeValue(ctx, r);
            }
        }
    }
    return JS_UNDEFINED;
}

static JSValue scHostCall(JSContext* ctx, JSValueConst this_val, int argc, JSValueConst* argv,
                          int magic, JSValue* func_data) {
    int32_t id = 0; int64_t sp = 0;
    ScScript* s; ScHostWrap* hw; const char* nm; wchar_t* wname; HRESULT hr;
    DISPID did = 0;
    VARIANT* vars = NULL;
    int i;
    JSValue out;
    (void)this_val; (void)magic;
    JS_ToInt32(ctx, &id, func_data[0]);
    JS_ToInt64(ctx, &sp, func_data[1]);
    s = (ScScript*)(intptr_t)sp;
    if (!s || id < 0 || id >= s->nhosts) return JS_UNDEFINED;
    hw = s->hosts[id];
    if (!hw || !hw->disp) return JS_UNDEFINED;

    nm = JS_ToCString(ctx, func_data[2]);
    if (!nm) return JS_UNDEFINED;
    wname = scUtf8ToWideAlloc(nm);
    JS_FreeCString(ctx, nm);
    {
        OLECHAR* names[1];
        names[0] = wname;
        hr = hw->disp->lpVtbl->GetIDsOfNames(hw->disp, &IID_NULL, names, 1, LOCALE_USER_DEFAULT, &did);
    }
    free(wname);
    if (FAILED(hr)) {
        JS_ThrowTypeError(ctx, "unknown host member");
        return JS_EXCEPTION;
    }
    if (argc > 0) vars = (VARIANT*)calloc((size_t)argc, sizeof(VARIANT));
    for (i = 0; i < argc; i++) {
        /* JSValue -> VARIANT (numbers/strings/bool only) */
        VariantInit(&vars[i]);
        if (JS_IsString(argv[i])) {
            const char* u = JS_ToCString(ctx, argv[i]);
            wchar_t* w = scUtf8ToWideAlloc(u ? u : "");
            V_VT(&vars[i]) = VT_BSTR; V_BSTR(&vars[i]) = SysAllocString(w ? w : L"");
            if (u) JS_FreeCString(ctx, u);
            free(w);
        } else if (JS_IsBool(argv[i])) {
            V_VT(&vars[i]) = VT_BOOL; V_BOOL(&vars[i]) = JS_ToBool(ctx, argv[i]) ? VARIANT_TRUE : VARIANT_FALSE;
        } else if (JS_IsNumber(argv[i])) {
            double d = 0; int32_t k = 0;
            JS_ToFloat64(ctx, &d, argv[i]);
            if (JS_ToInt32(ctx, &k, argv[i]) == 0 && (double)k == d) { V_VT(&vars[i]) = VT_I4; V_I4(&vars[i]) = k; }
            else { V_VT(&vars[i]) = VT_R8; V_R8(&vars[i]) = d; }
        } else {
            V_VT(&vars[i]) = VT_EMPTY;
        }
    }
    out = scHostInvoke(s, hw->disp, did, DISPATCH_METHOD | DISPATCH_PROPERTYGET, vars, argc, 0);
    for (i = 0; i < argc; i++) VariantClear(&vars[i]);
    free(vars);
    return out;
}

static JSValue scWrapDispatch(ScScript* s, IDispatch* disp) {
    JSContext* ctx = s->ctx;
    int id;
    ScHostWrap* hw;
    JSValue idv, sv, bridge, fn, argv[1], proxy;

    if (!disp) return JS_NULL;
    if (!scEnsureProxyFactory(s)) return JS_UNDEFINED;
    if (s->nhosts >= s->capHosts) {
        int nc = s->capHosts ? s->capHosts * 2 : 8;
        ScHostWrap** nh = (ScHostWrap**)realloc(s->hosts, sizeof(ScHostWrap*) * (size_t)nc);
        if (!nh) return JS_UNDEFINED;
        s->hosts = nh; s->capHosts = nc;
    }
    hw = (ScHostWrap*)calloc(1, sizeof(ScHostWrap));
    if (!hw) return JS_UNDEFINED;
    hw->disp = disp;
    disp->lpVtbl->AddRef(disp);
    id = s->nhosts;
    s->hosts[s->nhosts++] = hw;

    idv = JS_NewInt32(ctx, id);
    sv = JS_NewInt64(ctx, (int64_t)(intptr_t)s);
    bridge = JS_NewObject(ctx);
    {
        JSValue d[2];
        d[0] = JS_DupValue(ctx, idv); d[1] = JS_DupValue(ctx, sv);
        JS_SetPropertyStr(ctx, bridge, "g", JS_NewCFunctionData(ctx, scHostGet2, 1, 0, 2, d));
        JS_FreeValue(ctx, d[0]); JS_FreeValue(ctx, d[1]);
        d[0] = JS_DupValue(ctx, idv); d[1] = JS_DupValue(ctx, sv);
        JS_SetPropertyStr(ctx, bridge, "s", JS_NewCFunctionData(ctx, scHostSet, 2, 0, 2, d));
        JS_FreeValue(ctx, d[0]); JS_FreeValue(ctx, d[1]);
        d[0] = JS_DupValue(ctx, idv); d[1] = JS_DupValue(ctx, sv);
        JS_SetPropertyStr(ctx, bridge, "a", JS_NewCFunctionData(ctx, scHostDefault, 1, 0, 2, d));
        JS_FreeValue(ctx, d[0]); JS_FreeValue(ctx, d[1]);
    }
    fn = JS_DupValue(ctx, s->proxyFactory);
    argv[0] = bridge;
    proxy = JS_Call(ctx, fn, JS_UNDEFINED, 1, argv);
    JS_FreeValue(ctx, fn);
    JS_FreeValue(ctx, bridge);
    JS_FreeValue(ctx, idv);
    JS_FreeValue(ctx, sv);
    return proxy;
}

/* ------------------------------------------------------------------ */
/* global helpers: enumerate user functions, find a function by name   */
/* ------------------------------------------------------------------ */
static JSValue scGetGlobalFn(ScScript* s, const wchar_t* name) {
    char* u = scWideToUtf8Alloc(name);
    JSValue global = JS_GetGlobalObject(s->ctx);
    JSValue fn = JS_GetPropertyStr(s->ctx, global, u ? u : "");
    JS_FreeValue(s->ctx, global);
    free(u);
    return fn;
}

typedef struct ScProcInfo {
    wchar_t* name;
    LONG nargs;
    int hasret;
} ScProcInfo;

static int scCollectProcs(ScScript* s, ScProcInfo** out, int* outCount) {
    JSContext* ctx;
    JSValue global;
    JSPropertyEnum* tab = NULL;
    uint32_t len = 0, i;
    ScProcInfo* arr = NULL;
    int n = 0;
    *out = NULL; *outCount = 0;
    if (!scEnsure(s)) return 0;
    ctx = s->ctx;
    global = JS_GetGlobalObject(ctx);
    if (JS_GetOwnPropertyNames(ctx, &tab, &len, global, JS_GPN_STRING_MASK) < 0) { JS_FreeValue(ctx, global); return 0; }
    if (len > 0) arr = (ScProcInfo*)calloc(len, sizeof(ScProcInfo));
    for (i = 0; i < len && arr; i++) {
        const char* nm = JS_AtomToCString(ctx, tab[i].atom);
        wchar_t* w;
        JSValue v;
        if (!nm) continue;
        w = scUtf8ToWideAlloc(nm);
        JS_FreeCString(ctx, nm);
        if (!w) continue;
        if (scIsBuiltinName(s, w)) { free(w); continue; }
        v = JS_GetProperty(ctx, global, tab[i].atom);
        if (JS_IsFunction(ctx, v)) {
            JSValue ln = JS_GetPropertyStr(ctx, v, "length");
            int32_t na = 0;
            JS_ToInt32(ctx, &na, ln);
            JS_FreeValue(ctx, ln);
            arr[n].name = w; arr[n].nargs = na; arr[n].hasret = 1;
            n++;
        } else {
            free(w);
        }
        JS_FreeValue(ctx, v);
    }
    JS_FreePropertyEnum(ctx, tab, len);
    JS_FreeValue(ctx, global);
    *out = arr; *outCount = n;
    return 1;
}

static void scFreeProcs(ScProcInfo* arr, int n) {
    int i;
    if (!arr) return;
    for (i = 0; i < n; i++) free(arr[i].name);
    free(arr);
}

/* ------------------------------------------------------------------ */
/* ScScript IDispatch                                                  */
/* ------------------------------------------------------------------ */
static HRESULT scIds(LPOLESTR* names, UINT cNames, DISPID* ids) {
    UINT i;
    if (!names || !ids) return E_POINTER;
    for (i = 0; i < cNames; i++) {
        const wchar_t* n = names[i];
        if      (!_wcsicmp(n, L"Language"))        ids[i] = SC_DID_LANGUAGE;
        else if (!_wcsicmp(n, L"State"))           ids[i] = SC_DID_STATE;
        else if (!_wcsicmp(n, L"SitehWnd"))        ids[i] = SC_DID_SITEHWND;
        else if (!_wcsicmp(n, L"Timeout"))         ids[i] = SC_DID_TIMEOUT;
        else if (!_wcsicmp(n, L"AllowUI"))         ids[i] = SC_DID_ALLOWUI;
        else if (!_wcsicmp(n, L"UseSafeSubset"))   ids[i] = SC_DID_SAFESUBSET;
        else if (!_wcsicmp(n, L"Modules"))         ids[i] = SC_DID_MODULES;
        else if (!_wcsicmp(n, L"Error"))           ids[i] = SC_DID_ERROR;
        else if (!_wcsicmp(n, L"CodeObject"))      ids[i] = SC_DID_CODEOBJECT;
        else if (!_wcsicmp(n, L"Procedures"))      ids[i] = SC_DID_PROCEDURES;
        else if (!_wcsicmp(n, L"AddCode"))         ids[i] = SC_DID_ADDCODE;
        else if (!_wcsicmp(n, L"Eval"))            ids[i] = SC_DID_EVAL;
        else if (!_wcsicmp(n, L"ExecuteStatement")) ids[i] = SC_DID_EXECSTMT;
        else if (!_wcsicmp(n, L"Run"))             ids[i] = SC_DID_RUN;
        else if (!_wcsicmp(n, L"AddObject"))       ids[i] = SC_DID_ADDOBJECT;
        else if (!_wcsicmp(n, L"Reset"))           ids[i] = SC_DID_RESET;
        else if (!_wcsicmp(n, L"_AboutBox"))       ids[i] = SC_DID_ABOUTBOX;
        else { ids[i] = DISPID_UNKNOWN; return DISP_E_UNKNOWNNAME; }
    }
    return S_OK;
}

static HRESULT STDMETHODCALLTYPE scScript_GetIDsOfNames(IDispatch* p, REFIID riid, LPOLESTR* names,
                                                        UINT cNames, LCID lcid, DISPID* ids) {
    (void)p; (void)riid; (void)lcid;
    return scIds(names, cNames, ids);
}

static void* scNewScript(void);

static HRESULT STDMETHODCALLTYPE scProcs_Invoke(IDispatch* p, DISPID id, REFIID riid, LCID lcid,
                                                WORD flags, DISPPARAMS* dp, VARIANT* res,
                                                EXCEPINFO* ei, UINT* argErr);
static HRESULT STDMETHODCALLTYPE scMods_Invoke(IDispatch* p, DISPID id, REFIID riid, LCID lcid,
                                               WORD flags, DISPPARAMS* dp, VARIANT* res,
                                               EXCEPINFO* ei, UINT* argErr);

static HRESULT STDMETHODCALLTYPE scScript_Invoke(IDispatch* p, DISPID id, REFIID riid, LCID lcid,
                                                 WORD flags, DISPPARAMS* dp, VARIANT* res,
                                                 EXCEPINFO* ei, UINT* argErr) {
    ScScript* s = (ScScript*)p;
    (void)riid; (void)lcid;

    if (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) {
        VARIANT* v = scArg(dp, 0);
        switch (id) {
            case SC_DID_LANGUAGE: {
                BSTR b = scVarToBstr(v);
                if (s->lang) SysFreeString(s->lang);
                s->lang = b;
                return S_OK;               /* value stored, ignored by the engine */
            }
            case SC_DID_TIMEOUT:  s->timeout = scVarToLong(v, s->timeout); return S_OK;
            case SC_DID_SITEHWND: s->siteHwnd = scVarToLong(v, s->siteHwnd); return S_OK;
            case SC_DID_ALLOWUI:  s->allowUI = scVarToBool(v, s->allowUI); return S_OK;
            case SC_DID_SAFESUBSET: s->useSafeSubset = scVarToBool(v, s->useSafeSubset); return S_OK;
            case SC_DID_STATE: return S_OK;   /* read-only in practice */
            default: return DISP_E_MEMBERNOTFOUND;
        }
    }

    if (flags & DISPATCH_PROPERTYGET) {
        switch (id) {
            case SC_DID_LANGUAGE: if (res) { V_VT(res) = VT_BSTR; V_BSTR(res) = SysAllocString(s->lang ? s->lang : L"JScript"); } return S_OK;
            case SC_DID_STATE:    if (res) { V_VT(res) = VT_I2;  V_I2(res) = 0; } return S_OK;
            case SC_DID_SITEHWND: if (res) { V_VT(res) = VT_I4;  V_I4(res) = s->siteHwnd; } return S_OK;
            case SC_DID_TIMEOUT:  if (res) { V_VT(res) = VT_I4;  V_I4(res) = s->timeout; } return S_OK;
            case SC_DID_ALLOWUI:  if (res) { V_VT(res) = VT_BOOL; V_BOOL(res) = s->allowUI ? VARIANT_TRUE : VARIANT_FALSE; } return S_OK;
            case SC_DID_SAFESUBSET: if (res) { V_VT(res) = VT_BOOL; V_BOOL(res) = s->useSafeSubset ? VARIANT_TRUE : VARIANT_FALSE; } return S_OK;
            case SC_DID_MODULES: {
                ScMods* mo = (ScMods*)calloc(1, sizeof(ScMods)); if (!mo) return E_OUTOFMEMORY;
                mo->lpVtbl = &g_scModsVtbl; mo->ref = 1; mo->owner = s; s->ref++;
                if (dp && dp->cArgs > 0) {   /* late-bound sc.Modules(i) -> default Item(i) */
                    HRESULT hr = scMods_Invoke((IDispatch*)mo, DISPID_VALUE, riid, lcid, flags, dp, res, ei, argErr);
                    mo->lpVtbl->Release((IDispatch*)mo);
                    return hr;
                }
                if (res) { V_VT(res) = VT_DISPATCH; V_DISPATCH(res) = (IDispatch*)mo; }
                else mo->lpVtbl->Release((IDispatch*)mo);
                return S_OK;
            }
            case SC_DID_ERROR: {
                if (res) { ScErr* eo = (ScErr*)calloc(1, sizeof(ScErr)); if (!eo) return E_OUTOFMEMORY;
                           eo->lpVtbl = &g_scErrVtbl; eo->ref = 1; eo->owner = s; s->ref++;
                           V_VT(res) = VT_DISPATCH; V_DISPATCH(res) = (IDispatch*)eo; }
                return S_OK;
            }
            case SC_DID_PROCEDURES: {
                ScProcs* po = (ScProcs*)calloc(1, sizeof(ScProcs)); if (!po) return E_OUTOFMEMORY;
                po->lpVtbl = &g_scProcsVtbl; po->ref = 1; po->owner = s; s->ref++;
                if (dp && dp->cArgs > 0) {   /* late-bound sc.Procedures(i) -> default Item(i) */
                    HRESULT hr = scProcs_Invoke((IDispatch*)po, DISPID_VALUE, riid, lcid, flags, dp, res, ei, argErr);
                    po->lpVtbl->Release((IDispatch*)po);
                    return hr;
                }
                if (res) { V_VT(res) = VT_DISPATCH; V_DISPATCH(res) = (IDispatch*)po; }
                else po->lpVtbl->Release((IDispatch*)po);
                return S_OK;
            }
            case SC_DID_CODEOBJECT: {
                if (res) { ScCode* co = (ScCode*)calloc(1, sizeof(ScCode)); if (!co) return E_OUTOFMEMORY;
                           co->lpVtbl = &g_scCodeVtbl; co->ref = 1; co->owner = s; s->ref++;
                           V_VT(res) = VT_DISPATCH; V_DISPATCH(res) = (IDispatch*)co; }
                return S_OK;
            }
            default: break;
        }
        if (!(flags & DISPATCH_METHOD)) return DISP_E_MEMBERNOTFOUND;
    }

    if (flags & DISPATCH_METHOD) {
        switch (id) {
            case SC_DID_ADDCODE:
            case SC_DID_EXECSTMT: {
                BSTR code = scVarToBstr(scArg(dp, 0));
                JSValue r;
                if (!scEnsure(s)) { SysFreeString(code); return vb6_ComFailExcep(ei, SC_ERRNUM, L"cannot create script engine", L"script error"); }
                r = scEvalWide(s, code ? code : L"");
                SysFreeString(code);
                if (JS_IsException(r)) { JS_FreeValue(s->ctx, r); return scJsError(s, ei); }
                JS_FreeValue(s->ctx, r);
                return S_OK;
            }
            case SC_DID_EVAL: {
                BSTR code = scVarToBstr(scArg(dp, 0));
                JSValue r;
                if (!scEnsure(s)) { SysFreeString(code); return vb6_ComFailExcep(ei, SC_ERRNUM, L"cannot create script engine", L"script error"); }
                r = scEvalWide(s, code ? code : L"");
                SysFreeString(code);
                if (JS_IsException(r)) { JS_FreeValue(s->ctx, r); return scJsError(s, ei); }
                if (res) scJsToVar(s, r, res);
                JS_FreeValue(s->ctx, r);
                return S_OK;
            }
            case SC_DID_RUN: {
                BSTR name = scVarToBstr(scArg(dp, 0));
                JSValue fn;
                VARIANT* vargs = NULL;
                UINT vn = 0, i;
                if (!scEnsure(s)) { SysFreeString(name); return vb6_ComFailExcep(ei, SC_ERRNUM, L"cannot create script engine", L"script error"); }
                fn = scGetGlobalFn(s, name ? name : L"");
                if (!JS_IsFunction(s->ctx, fn)) {
                    JS_FreeValue(s->ctx, fn);
                    {
                        wchar_t msg[256];
                        swprintf(msg, sizeof(msg)/sizeof(msg[0]), L"procedure '%ls' not found", name ? name : L"");
                        SysFreeString(name);
                        return vb6_ComFailExcep(ei, SC_ERRNUM, msg, L"procedure not found");
                    }
                }
                /* args: either a single VARIANT array (VB6 Run "F", Array(a,b)) or
                   the remaining positional args (Run "F", a, b) */
                if (dp && dp->cArgs >= 2) {
                    VARIANT* a1 = scArg(dp, 1);
                    if (dp->cArgs == 2 && a1 && (V_VT(a1) == (VT_ARRAY | VT_VARIANT) || V_VT(a1) == (VT_ARRAY | VT_VARIANT | VT_BYREF))) {
                        SAFEARRAY* psa = NULL;
                        if (V_VT(a1) == (VT_ARRAY | VT_VARIANT)) psa = V_ARRAY(a1);
                        else { SAFEARRAY** ppsa = (SAFEARRAY**)(void*)V_ARRAY(a1); if (ppsa && *ppsa) psa = *ppsa; }
                        if (psa) {
                            LONG lo = 0, hi = -1, k;
                            if (SafeArrayGetLBound(psa, 1, &lo) == S_OK && SafeArrayGetUBound(psa, 1, &hi) == S_OK && hi >= lo) {
                                vn = (UINT)(hi - lo + 1);
                                vargs = (VARIANT*)calloc(vn, sizeof(VARIANT));
                                for (k = lo; k <= hi; k++) {
                                    VARIANT e; VariantInit(&e);
                                    if (SUCCEEDED(SafeArrayGetElement(psa, &k, &e))) { vargs[k - lo] = e; }
                                }
                            }
                        }
                    } else {
                        vn = dp->cArgs - 1;
                        vargs = (VARIANT*)calloc(vn, sizeof(VARIANT));
                        for (i = 0; i < vn; i++) {
                            VARIANT* v = scArg(dp, i + 1);
                            VariantInit(&vargs[i]);
                            if (v) VariantCopy(&vargs[i], v);
                        }
                    }
                }
                {
                    JSValue* jv = NULL;
                    JSValue r;
                    if (vn > 0) jv = (JSValue*)calloc(vn, sizeof(JSValue));
                    for (i = 0; i < vn; i++) jv[i] = scVarToJs(s, &vargs[i]);
                    s->deadline = (s->timeout > 0) ? (GetTickCount64() + (ULONGLONG)s->timeout) : 0;
                    s->timedOut = 0;
                    r = JS_Call(s->ctx, fn, JS_UNDEFINED, (int)vn, jv);
                    s->deadline = 0;
                    for (i = 0; i < vn; i++) { JS_FreeValue(s->ctx, jv[i]); VariantClear(&vargs[i]); }
                    free(jv); free(vargs);
                    SysFreeString(name);
                    JS_FreeValue(s->ctx, fn);
                    if (JS_IsException(r)) { JS_FreeValue(s->ctx, r); return scJsError(s, ei); }
                    if (res) scJsToVar(s, r, res);
                    JS_FreeValue(s->ctx, r);
                    return S_OK;
                }
            }
            case SC_DID_ADDOBJECT: {
                BSTR name = scVarToBstr(scArg(dp, 0));
                VARIANT* v1 = scArg(dp, 1);
                IDispatch* disp = NULL;
                if (v1) {
                    VARIANT* vv = scUnref(v1);
                    if (vv && V_VT(vv) == VT_DISPATCH) disp = V_DISPATCH(vv);
                    else if (vv && V_VT(vv) == VT_UNKNOWN && V_UNKNOWN(vv)) {
                        /* QI for IDispatch */
                        if (FAILED(V_UNKNOWN(vv)->lpVtbl->QueryInterface(V_UNKNOWN(vv), &IID_IDispatch, (void**)&disp))) disp = NULL;
                    }
                }
                if (!disp) {
                    SysFreeString(name);
                    return vb6_ComFailExcep(ei, SC_ERRNUM, L"AddObject: Object parameter is not an IDispatch", L"script error");
                }
                if (!scEnsure(s)) { SysFreeString(name); return vb6_ComFailExcep(ei, SC_ERRNUM, L"cannot create script engine", L"script error"); }
                {
                    JSValue proxy = scWrapDispatch(s, disp);
                    char* u = scWideToUtf8Alloc(name ? name : L"");
                    JSValue global;
                    if (JS_IsException(proxy)) { free(u); SysFreeString(name); return scJsError(s, ei); }
                    global = JS_GetGlobalObject(s->ctx);
                    JS_SetPropertyStr(s->ctx, global, u ? u : "", JS_DupValue(s->ctx, proxy));
                    JS_FreeValue(s->ctx, global);
                    JS_FreeValue(s->ctx, proxy);
                    free(u);
                }
                SysFreeString(name);
                return S_OK;
            }
            case SC_DID_RESET: {
                if (s->inited) scFreeEngine(s);
                return S_OK;
            }
            case SC_DID_ABOUTBOX:
                return S_OK;
            default:
                return DISP_E_MEMBERNOTFOUND;
        }
    }
    return DISP_E_MEMBERNOTFOUND;
}

static ULONG STDMETHODCALLTYPE scScript_AddRef(IDispatch* p) { return (ULONG)InterlockedIncrement(&((ScScript*)p)->ref); }
static ULONG STDMETHODCALLTYPE scScript_Release(IDispatch* p) {
    ScScript* s = (ScScript*)p;
    LONG left = InterlockedDecrement(&s->ref);
    if (left == 0) scScriptRelease(s);
    return (ULONG)left;
}
static HRESULT STDMETHODCALLTYPE scScript_QI(IDispatch* p, REFIID riid, void** ppv) { return scQI(p, riid, ppv); }

static const IDispatchVtbl g_scScriptVtbl = {
    scScript_QI, scScript_AddRef, scScript_Release,
    scGetTypeInfoCount0, scGetTypeInfo0, scScript_GetIDsOfNames, scScript_Invoke
};

static void scScriptRelease(ScScript* s) {
    if (!s) return;
    scFreeEngine(s);
    if (s->lang) SysFreeString(s->lang);
    scClearError(s);
    free(s);
}

static void* scNewScript(void) {
    ScScript* s = (ScScript*)calloc(1, sizeof(ScScript));
    if (!s) return NULL;
    s->lpVtbl = &g_scScriptVtbl;
    s->ref = 1;
    s->lang = SysAllocString(L"JScript");
    s->timeout = 10000;
    s->allowUI = 1;
    s->useSafeSubset = 0;
    s->state = 0;
    return (void*)s;
}

/* ------------------------------------------------------------------ */
/* ScErr (IScriptError)                                                */
/* ------------------------------------------------------------------ */
static HRESULT STDMETHODCALLTYPE scErr_GetIDsOfNames(IDispatch* p, REFIID riid, LPOLESTR* names,
                                                     UINT cNames, LCID lcid, DISPID* ids) {
    (void)p; (void)riid; (void)lcid;
    if (!names || !ids) return E_POINTER;
    {
        UINT i;
        for (i = 0; i < cNames; i++) {
            const wchar_t* n = names[i];
            if      (!_wcsicmp(n, L"Number"))      ids[i] = SC_ERR_NUMBER;
            else if (!_wcsicmp(n, L"Source"))      ids[i] = SC_ERR_SOURCE;
            else if (!_wcsicmp(n, L"Description")) ids[i] = SC_ERR_DESCRIPTION;
            else if (!_wcsicmp(n, L"HelpFile"))    ids[i] = SC_ERR_HELPFILE;
            else if (!_wcsicmp(n, L"HelpContext")) ids[i] = SC_ERR_HELPCONTEXT;
            else if (!_wcsicmp(n, L"Text"))        ids[i] = SC_ERR_TEXT;
            else if (!_wcsicmp(n, L"Line"))        ids[i] = SC_ERR_LINE;
            else if (!_wcsicmp(n, L"Column"))      ids[i] = SC_ERR_COLUMN;
            else if (!_wcsicmp(n, L"Clear"))       ids[i] = SC_ERR_CLEAR;
            else { ids[i] = DISPID_UNKNOWN; return DISP_E_UNKNOWNNAME; }
        }
    }
    return S_OK;
}

static HRESULT STDMETHODCALLTYPE scErr_Invoke(IDispatch* p, DISPID id, REFIID riid, LCID lcid,
                                              WORD flags, DISPPARAMS* dp, VARIANT* res,
                                              EXCEPINFO* ei, UINT* argErr) {
    ScErr* e = (ScErr*)p;
    ScScript* s = e->owner;
    (void)riid; (void)lcid; (void)dp; (void)ei; (void)argErr;
    if (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) return DISP_E_MEMBERNOTFOUND;
    if ((flags & DISPATCH_METHOD) && id == SC_ERR_CLEAR) { scClearError(s); return S_OK; }
    if (!(flags & DISPATCH_PROPERTYGET)) return DISP_E_MEMBERNOTFOUND;
    if (!res) return S_OK;
    switch (id) {
        case SC_ERR_NUMBER:      V_VT(res) = VT_I4; V_I4(res) = (LONG)s->errNum; return S_OK;
        case SC_ERR_SOURCE:      V_VT(res) = VT_BSTR; V_BSTR(res) = SysAllocString(s->errSource ? s->errSource : L""); return S_OK;
        case SC_ERR_DESCRIPTION: V_VT(res) = VT_BSTR; V_BSTR(res) = SysAllocString(s->errDesc ? s->errDesc : L""); return S_OK;
        case SC_ERR_HELPFILE:    V_VT(res) = VT_BSTR; V_BSTR(res) = SysAllocString(s->errHelp ? s->errHelp : L""); return S_OK;
        case SC_ERR_HELPCONTEXT: V_VT(res) = VT_I4; V_I4(res) = s->errHelpCtx; return S_OK;
        case SC_ERR_TEXT:        V_VT(res) = VT_BSTR; V_BSTR(res) = SysAllocString(s->errText ? s->errText : L""); return S_OK;
        case SC_ERR_LINE:        V_VT(res) = VT_I4; V_I4(res) = s->errLine; return S_OK;
        case SC_ERR_COLUMN:      V_VT(res) = VT_I4; V_I4(res) = s->errCol; return S_OK;
    }
    return DISP_E_MEMBERNOTFOUND;
}
static ULONG STDMETHODCALLTYPE scErr_AddRef(IDispatch* p) { return (ULONG)InterlockedIncrement(&((ScErr*)p)->ref); }
static ULONG STDMETHODCALLTYPE scErr_Release(IDispatch* p) {
    ScErr* e = (ScErr*)p;
    LONG left = InterlockedDecrement(&e->ref);
    if (left == 0) { if (e->owner) e->owner->lpVtbl->Release((IDispatch*)e->owner); free(e); }
    return (ULONG)left;
}
static const IDispatchVtbl g_scErrVtbl = { scQI, scErr_AddRef, scErr_Release, scGetTypeInfoCount0, scGetTypeInfo0, scErr_GetIDsOfNames, scErr_Invoke };

/* ------------------------------------------------------------------ */
/* ScProcs (IScriptProcedureCollection)                                */
/* ------------------------------------------------------------------ */
static HRESULT STDMETHODCALLTYPE scProcs_GetIDsOfNames(IDispatch* p, REFIID riid, LPOLESTR* names,
                                                       UINT cNames, LCID lcid, DISPID* ids) {
    (void)p; (void)riid; (void)lcid;
    if (!names || !ids) return E_POINTER;
    {
        UINT i;
        for (i = 0; i < cNames; i++) {
            const wchar_t* n = names[i];
            if      (!_wcsicmp(n, L"Item"))  ids[i] = DISPID_VALUE;
            else if (!_wcsicmp(n, L"Count")) ids[i] = 1;
            else if (!_wcsicmp(n, L"_NewEnum")) ids[i] = DISPID_NEWENUM;
            else { ids[i] = DISPID_UNKNOWN; return DISP_E_UNKNOWNNAME; }
        }
    }
    return S_OK;
}

static HRESULT STDMETHODCALLTYPE scProcs_Invoke(IDispatch* p, DISPID id, REFIID riid, LCID lcid,
                                                WORD flags, DISPPARAMS* dp, VARIANT* res,
                                                EXCEPINFO* ei, UINT* argErr) {
    ScProcs* pc = (ScProcs*)p;
    ScScript* s = pc->owner;
    ScProcInfo* arr = NULL; int n = 0;
    (void)riid; (void)lcid; (void)ei; (void)argErr;
    if (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) return DISP_E_MEMBERNOTFOUND;

    if (id == 1) {   /* Count */
        if (!scCollectProcs(s, &arr, &n)) return E_FAIL;
        scFreeProcs(arr, n);
        if (res) { V_VT(res) = VT_I4; V_I4(res) = n; }
        return S_OK;
    }
    if (id == DISPID_VALUE) {   /* Item(index|name) */
        VARIANT* a = scArg(dp, 0);
        int idx = -1;
        if (!scCollectProcs(s, &arr, &n)) return E_FAIL;
        if (a) {
            VARIANT* vv = scUnref(a);
            if (vv && (V_VT(vv) == VT_BSTR)) {
                int k;
                for (k = 0; k < n; k++) if (arr[k].name && _wcsicmp(arr[k].name, V_BSTR(vv)) == 0) { idx = k; break; }
            } else {
                LONG li = scVarToLong(a, 0);
                if (li >= 1 && li <= n) idx = (int)(li - 1);
            }
        }
        if (idx < 0) {
            scFreeProcs(arr, n);
            if (res) { V_VT(res) = VT_EMPTY; }
            /* mirror msscript: subscript out of range 0x800A0009 */
            return vb6_ComFailExcep(ei, 9, L"\u4e0b\u6807\u8d8a\u754c", L"subscript out of range");
        }
        {
            ScProc* po = (ScProc*)calloc(1, sizeof(ScProc));
            if (!po) { scFreeProcs(arr, n); return E_OUTOFMEMORY; }
            po->lpVtbl = &g_scProcVtbl; po->ref = 1;
            po->name = SysAllocString(arr[idx].name ? arr[idx].name : L"");
            po->nargs = arr[idx].nargs; po->hasret = arr[idx].hasret;
            if (res) { V_VT(res) = VT_DISPATCH; V_DISPATCH(res) = (IDispatch*)po; }
        }
        scFreeProcs(arr, n);
        return S_OK;
    }
    if (id == DISPID_NEWENUM) return DISP_E_MEMBERNOTFOUND;
    return DISP_E_MEMBERNOTFOUND;
}
static ULONG STDMETHODCALLTYPE scProcs_AddRef(IDispatch* p) { return (ULONG)InterlockedIncrement(&((ScProcs*)p)->ref); }
static ULONG STDMETHODCALLTYPE scProcs_Release(IDispatch* p) {
    ScProcs* o = (ScProcs*)p;
    LONG left = InterlockedDecrement(&o->ref);
    if (left == 0) { if (o->owner) o->owner->lpVtbl->Release((IDispatch*)o->owner); free(o); }
    return (ULONG)left;
}
static const IDispatchVtbl g_scProcsVtbl = { scQI, scProcs_AddRef, scProcs_Release, scGetTypeInfoCount0, scGetTypeInfo0, scProcs_GetIDsOfNames, scProcs_Invoke };

/* ------------------------------------------------------------------ */
/* ScProc (IScriptProcedure)                                           */
/* ------------------------------------------------------------------ */
static HRESULT STDMETHODCALLTYPE scProc_GetIDsOfNames(IDispatch* p, REFIID riid, LPOLESTR* names,
                                                      UINT cNames, LCID lcid, DISPID* ids) {
    (void)p; (void)riid; (void)lcid;
    if (!names || !ids) return E_POINTER;
    {
        UINT i;
        for (i = 0; i < cNames; i++) {
            const wchar_t* n = names[i];
            if      (!_wcsicmp(n, L"Name"))           ids[i] = SC_PROC_NAME;
            else if (!_wcsicmp(n, L"NumArgs"))        ids[i] = SC_PROC_NUMARGS;
            else if (!_wcsicmp(n, L"HasReturnValue")) ids[i] = SC_PROC_HASRET;
            else { ids[i] = DISPID_UNKNOWN; return DISP_E_UNKNOWNNAME; }
        }
    }
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE scProc_Invoke(IDispatch* p, DISPID id, REFIID riid, LCID lcid,
                                               WORD flags, DISPPARAMS* dp, VARIANT* res,
                                               EXCEPINFO* ei, UINT* argErr) {
    ScProc* o = (ScProc*)p;
    (void)riid; (void)lcid; (void)dp; (void)ei; (void)argErr;
    if (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) return DISP_E_MEMBERNOTFOUND;
    if (!res) return S_OK;
    switch (id) {
        case SC_PROC_NAME:    V_VT(res) = VT_BSTR; V_BSTR(res) = SysAllocString(o->name ? o->name : L""); return S_OK;
        case SC_PROC_NUMARGS: V_VT(res) = VT_I4; V_I4(res) = o->nargs; return S_OK;
        case SC_PROC_HASRET:  V_VT(res) = VT_BOOL; V_BOOL(res) = o->hasret ? VARIANT_TRUE : VARIANT_FALSE; return S_OK;
    }
    return DISP_E_MEMBERNOTFOUND;
}
static ULONG STDMETHODCALLTYPE scProc_AddRef(IDispatch* p) { return (ULONG)InterlockedIncrement(&((ScProc*)p)->ref); }
static ULONG STDMETHODCALLTYPE scProc_Release(IDispatch* p) {
    ScProc* o = (ScProc*)p;
    LONG left = InterlockedDecrement(&o->ref);
    if (left == 0) { if (o->name) SysFreeString(o->name); free(o); }
    return (ULONG)left;
}
static const IDispatchVtbl g_scProcVtbl = { scQI, scProc_AddRef, scProc_Release, scGetTypeInfoCount0, scGetTypeInfo0, scProc_GetIDsOfNames, scProc_Invoke };

/* ------------------------------------------------------------------ */
/* ScMods (IScriptModuleCollection): one "Global" module               */
/* ------------------------------------------------------------------ */
static HRESULT STDMETHODCALLTYPE scMods_GetIDsOfNames(IDispatch* p, REFIID riid, LPOLESTR* names,
                                                      UINT cNames, LCID lcid, DISPID* ids) {
    (void)p; (void)riid; (void)lcid;
    if (!names || !ids) return E_POINTER;
    {
        UINT i;
        for (i = 0; i < cNames; i++) {
            const wchar_t* n = names[i];
            if      (!_wcsicmp(n, L"Item"))  ids[i] = DISPID_VALUE;
            else if (!_wcsicmp(n, L"Count")) ids[i] = 1;
            else if (!_wcsicmp(n, L"Add"))   ids[i] = SC_MODS_ADD;
            else if (!_wcsicmp(n, L"_NewEnum")) ids[i] = DISPID_NEWENUM;
            else { ids[i] = DISPID_UNKNOWN; return DISP_E_UNKNOWNNAME; }
        }
    }
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE scMods_Invoke(IDispatch* p, DISPID id, REFIID riid, LCID lcid,
                                               WORD flags, DISPPARAMS* dp, VARIANT* res,
                                               EXCEPINFO* ei, UINT* argErr) {
    ScMods* mc = (ScMods*)p;
    ScScript* s = mc->owner;
    (void)riid; (void)lcid; (void)dp; (void)ei; (void)argErr;
    if (id == 1) { if (res) { V_VT(res) = VT_I4; V_I4(res) = 1; } return S_OK; }
    if (id == DISPID_VALUE) {
        VARIANT* a = scArg(dp, 0);
        LONG li = a ? scVarToLong(a, 1) : 1;
        if (li != 1) return vb6_ComFailExcep(ei, 9, L"\u4e0b\u6807\u8d8a\u754c", L"subscript out of range");
        if (res) {
            ScMod* mo = (ScMod*)calloc(1, sizeof(ScMod));
            if (!mo) return E_OUTOFMEMORY;
            mo->lpVtbl = &g_scModVtbl; mo->ref = 1; mo->owner = s; s->ref++;
            mo->name = SysAllocString(L"Global");
            V_VT(res) = VT_DISPATCH; V_DISPATCH(res) = (IDispatch*)mo;
        }
        return S_OK;
    }
    return DISP_E_MEMBERNOTFOUND;
}
static ULONG STDMETHODCALLTYPE scMods_AddRef(IDispatch* p) { return (ULONG)InterlockedIncrement(&((ScMods*)p)->ref); }
static ULONG STDMETHODCALLTYPE scMods_Release(IDispatch* p) {
    ScMods* o = (ScMods*)p;
    LONG left = InterlockedDecrement(&o->ref);
    if (left == 0) { if (o->owner) o->owner->lpVtbl->Release((IDispatch*)o->owner); free(o); }
    return (ULONG)left;
}
static const IDispatchVtbl g_scModsVtbl = { scQI, scMods_AddRef, scMods_Release, scGetTypeInfoCount0, scGetTypeInfo0, scMods_GetIDsOfNames, scMods_Invoke };

/* ------------------------------------------------------------------ */
/* ScMod (IScriptModule) - delegates to the ScriptControl              */
/* ------------------------------------------------------------------ */
static HRESULT STDMETHODCALLTYPE scMod_GetIDsOfNames(IDispatch* p, REFIID riid, LPOLESTR* names,
                                                     UINT cNames, LCID lcid, DISPID* ids) {
    (void)p; (void)riid; (void)lcid;
    if (!names || !ids) return E_POINTER;
    {
        UINT i;
        for (i = 0; i < cNames; i++) {
            const wchar_t* n = names[i];
            if (!_wcsicmp(n, L"Name"))             ids[i] = SC_MOD_NAME;
            else if (!_wcsicmp(n, L"CodeObject"))  ids[i] = SC_MOD_CODEOBJECT;
            else if (!_wcsicmp(n, L"Procedures"))  ids[i] = SC_MOD_PROCEDURES;
            else return scIds(names + i, cNames - i, ids + i);
        }
    }
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE scMod_Invoke(IDispatch* p, DISPID id, REFIID riid, LCID lcid,
                                              WORD flags, DISPPARAMS* dp, VARIANT* res,
                                              EXCEPINFO* ei, UINT* argErr) {
    ScMod* mo = (ScMod*)p;
    ScScript* s = mo->owner;
    if (id == SC_MOD_NAME) { if (res) { V_VT(res) = VT_BSTR; V_BSTR(res) = SysAllocString(mo->name ? mo->name : L"Global"); } return S_OK; }
    if (id == SC_MOD_CODEOBJECT || id == SC_MOD_PROCEDURES) {
        if (res) {
            if (id == SC_MOD_CODEOBJECT) {
                ScCode* co = (ScCode*)calloc(1, sizeof(ScCode));
                if (!co) return E_OUTOFMEMORY;
                co->lpVtbl = &g_scCodeVtbl; co->ref = 1; co->owner = s; s->ref++;
                V_VT(res) = VT_DISPATCH; V_DISPATCH(res) = (IDispatch*)co;
            } else {
                ScProcs* po = (ScProcs*)calloc(1, sizeof(ScProcs));
                if (!po) return E_OUTOFMEMORY;
                po->lpVtbl = &g_scProcsVtbl; po->ref = 1; po->owner = s; s->ref++;
                V_VT(res) = VT_DISPATCH; V_DISPATCH(res) = (IDispatch*)po;
            }
        }
        return S_OK;
    }
    return scScript_Invoke((IDispatch*)s, id, riid, lcid, flags, dp, res, ei, argErr);
}
static ULONG STDMETHODCALLTYPE scMod_AddRef(IDispatch* p) { return (ULONG)InterlockedIncrement(&((ScMod*)p)->ref); }
static ULONG STDMETHODCALLTYPE scMod_Release(IDispatch* p) {
    ScMod* o = (ScMod*)p;
    LONG left = InterlockedDecrement(&o->ref);
    if (left == 0) { if (o->name) SysFreeString(o->name); if (o->owner) o->owner->lpVtbl->Release((IDispatch*)o->owner); free(o); }
    return (ULONG)left;
}
static const IDispatchVtbl g_scModVtbl = { scQI, scMod_AddRef, scMod_Release, scGetTypeInfoCount0, scGetTypeInfo0, scMod_GetIDsOfNames, scMod_Invoke };

/* ------------------------------------------------------------------ */
/* ScCode (CodeObject): property access on the JS global object        */
/* ------------------------------------------------------------------ */
static unsigned scNameHash(const wchar_t* s) {
    unsigned h = 2166136261u;
    while (s && *s) {
        wchar_t c = *s++;
        if (c >= L'a' && c <= L'z') c -= 32;
        h ^= (unsigned)c; h *= 16777619u;
    }
    return h & 0x3FFFFFFFu;
}

static HRESULT STDMETHODCALLTYPE scCode_GetIDsOfNames(IDispatch* p, REFIID riid, LPOLESTR* names,
                                                      UINT cNames, LCID lcid, DISPID* ids) {
    ScCode* co = (ScCode*)p;
    (void)co; (void)riid; (void)lcid;
    if (!names || !ids) return E_POINTER;
    {
        UINT i;
        for (i = 0; i < cNames; i++) ids[i] = (DISPID)scNameHash(names[i]);
    }
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE scCode_Invoke(IDispatch* p, DISPID id, REFIID riid, LCID lcid,
                                               WORD flags, DISPPARAMS* dp, VARIANT* res,
                                               EXCEPINFO* ei, UINT* argErr) {
    ScCode* co = (ScCode*)p;
    ScScript* s = co->owner;
    (void)riid; (void)lcid; (void)argErr;
    if (!scEnsure(s)) return E_FAIL;
    {
        /* find the global property whose hash matches this dispid */
        JSValue global = JS_GetGlobalObject(s->ctx);
        JSPropertyEnum* tab = NULL; uint32_t len = 0, i;
        wchar_t* hit = NULL;
        if (JS_GetOwnPropertyNames(s->ctx, &tab, &len, global, JS_GPN_STRING_MASK) == 0) {
            for (i = 0; i < len; i++) {
                const char* nm = JS_AtomToCString(s->ctx, tab[i].atom);
                if (!nm) continue;
                {
                    wchar_t* w = scUtf8ToWideAlloc(nm);
                    JS_FreeCString(s->ctx, nm);
                    if (w && (DISPID)scNameHash(w) == id) { hit = w; break; }
                    free(w);
                }
            }
            JS_FreePropertyEnum(s->ctx, tab, len);
        }
        if (!hit) { JS_FreeValue(s->ctx, global); return DISP_E_MEMBERNOTFOUND; }
        {
            char* u = scWideToUtf8Alloc(hit);
            if (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) {
                VARIANT* a = scArg(dp, 0);
                JSValue jv = scVarToJs(s, a);
                JS_SetPropertyStr(s->ctx, global, u ? u : "", JS_DupValue(s->ctx, jv));
                JS_FreeValue(s->ctx, jv);
            } else {
                JSValue v = JS_GetPropertyStr(s->ctx, global, u ? u : "");
                if (res) scJsToVar(s, v, res);
                JS_FreeValue(s->ctx, v);
            }
            free(u);
        }
        free(hit);
        JS_FreeValue(s->ctx, global);
        return S_OK;
    }
}
static ULONG STDMETHODCALLTYPE scCode_AddRef(IDispatch* p) { return (ULONG)InterlockedIncrement(&((ScCode*)p)->ref); }
static ULONG STDMETHODCALLTYPE scCode_Release(IDispatch* p) {
    ScCode* o = (ScCode*)p;
    LONG left = InterlockedDecrement(&o->ref);
    if (left == 0) { if (o->owner) o->owner->lpVtbl->Release((IDispatch*)o->owner); free(o); }
    return (ULONG)left;
}
static const IDispatchVtbl g_scCodeVtbl = { scQI, scCode_AddRef, scCode_Release, scGetTypeInfoCount0, scGetTypeInfo0, scCode_GetIDsOfNames, scCode_Invoke };

/* ------------------------------------------------------------------ */
/* exported constructors                                               */
/* ------------------------------------------------------------------ */
void* vb6_Script_New(void) { return scNewScript(); }

int vb6_Script_IsProgramId(const wchar_t* progId) {
    if (!progId) return 0;
    return _wcsicmp(progId, L"MSScriptControl.ScriptControl") == 0
        || _wcsicmp(progId, L"MSScriptControl.ScriptControl.1") == 0
        || _wcsicmp(progId, L"ScriptControl") == 0;
}

int vb6_Script_IsClassName(const wchar_t* className) {
    if (!className) return 0;
    return vb6_Script_IsProgramId(className) || _wcsicmp(className, L"ScriptControl") == 0;
}

int vb6_Script_IsInstance(void* obj) {
    return obj && ((const IDispatchVtbl*)(*(void**)obj) == &g_scScriptVtbl);
}
