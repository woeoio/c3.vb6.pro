// vb6forms_ado.c — native Microsoft ActiveX Data Objects (ADODB) object model.
//
// b961: `New ADODB.Connection` / `New ADODB.Recordset` /
// `CreateObject("ADODB.Recordset")` / `ADODB.Command` / `Fields` / `Field` /
// `Parameters` / `Parameter` / `Errors` / `Error` / `Properties` / `Property` /
// `Stream` are implemented as in-process raw IDispatch objects.  They never
// CoCreateInstance msado*.dll / msadox*.dll; database access goes straight to
// odbc32.dll (loaded dynamically, zero import lib), and offline recordsets are
// plain heap rows/columns.
//
// The object layout intentionally starts with an IDispatchVtbl* so the existing
// late-binding RTL (vb6_ComCall / vb6_ComGetProp / vb6_ComSetProp / ...) works
// without any special-casing.  vtbl lives in the executable image (MEM_IMAGE),
// which keeps vb6_ComIsDispatchable / vb6_ComIsPseudoObject happy.

#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <oleauto.h>
#include <oaidl.h>
#include <sql.h>
#include <sqlext.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <wchar.h>
#include <stdarg.h>
#include "vb6com.h"

// vb6rtl_com.c (vb6rtl_variant.h) — declared here to keep this file on native VARIANT headers.
HRESULT vb6_ComChangeType(VARIANT *dest, const VARIANT *src, VARTYPE want);

#ifndef SQL_C_WCHAR
#define SQL_C_WCHAR 0xFFFF
#endif

// ---------------------------------------------------------------------------
// Object kinds
// ---------------------------------------------------------------------------
#define ADO_K_CONN      1
#define ADO_K_RS        2
#define ADO_K_FIELDS    3
#define ADO_K_FIELD     4
#define ADO_K_COMMAND   5
#define ADO_K_PARAMS    6
#define ADO_K_PARAM     7
#define ADO_K_ERRORS    8
#define ADO_K_ERROR     9
#define ADO_K_PROPS     10
#define ADO_K_PROP      11
#define ADO_K_STREAM    12
#define ADO_K_RECORD    13

typedef struct AdoObj AdoObj;
struct AdoObj {
    IDispatchVtbl* lpVtbl;
    LONG ref;
    int kind;
    int persistent;              // cached child owned by parent (one ref held by cache)
    int ownerPinned;             // persistent child holds a strong ref on owner while externally referenced
    AdoObj* owner;               // parent (weak); pinned strong while child has external refs
    int index;                   // 0-based field / parameter / error index
};

static const IDispatchVtbl g_adoVtbl;

static int adoIsRsKind(int k) { return k == ADO_K_RS || k == ADO_K_RECORD; }

static void adoFreeObj(AdoObj* o);
static void adoRelease(AdoObj* o);

static size_t adoObjSize(int kind);
static AdoObj* adoNewObj(int kind, int persistent) {
    AdoObj* o = (AdoObj*)calloc(1, adoObjSize(kind));
    if (!o) return NULL;
    o->lpVtbl = &g_adoVtbl;
    o->ref = 1;
    o->kind = kind;
    o->persistent = persistent;
    return o;
}

static void adoPinOwner(AdoObj* o) {
    if (o && o->persistent && o->owner && !o->ownerPinned && o->owner->lpVtbl == &g_adoVtbl) {
        o->ownerPinned = 1;
        InterlockedIncrement(&o->owner->ref);
    }
}
static void adoUnpinOwner(AdoObj* o) {
    if (o && o->ownerPinned) {
        AdoObj* owner = o->owner;
        o->ownerPinned = 0;
        if (owner) adoRelease(owner);
    }
}
static void adoAddRef(AdoObj* o) {
    if (!o) return;
    LONG r = InterlockedIncrement(&o->ref);
    if (o->persistent && r >= 2) adoPinOwner(o);
}
static void adoRelease(AdoObj* o) {
    if (!o) return;
    if (o->persistent) {
        LONG r = InterlockedDecrement(&o->ref);
        if (r < 1) InterlockedExchange(&o->ref, 1);
        if (r <= 1) adoUnpinOwner(o);
        return;
    }
    LONG r = InterlockedDecrement(&o->ref);
    if (r <= 0) adoFreeObj(o);
}

static void adoSetObjResult(VARIANT* r, AdoObj* o) {
    if (!r) return;
    VariantInit(r);
    if (!o) return;
    adoAddRef(o);
    r->vt = VT_DISPATCH;
    r->pdispVal = (IDispatch*)o;
}

static void adoSetOwnedObjResult(VARIANT* r, AdoObj* o) {
    if (!r) { if (o) adoRelease(o); return; }
    VariantInit(r);
    if (!o) return;
    r->vt = VT_DISPATCH;
    r->pdispVal = (IDispatch*)o;   // transfer the initial reference
}

// ---------------------------------------------------------------------------
// Tracing / small helpers
// ---------------------------------------------------------------------------
static int adoTrace(void) {
    static int t = -1;
    if (t < 0) {
        wchar_t buf[8];
        DWORD n = GetEnvironmentVariableW(L"C3_ADO_TRACE", buf, 8);
        t = (n > 0 && n < 8 && buf[0] && buf[0] != L'0') ? 1 : 0;
    }
    return t;
}

static wchar_t* adoDup(const wchar_t* s) {
    if (!s) return NULL;
    size_t n = wcslen(s);
    wchar_t* p = (wchar_t*)malloc((n + 1) * sizeof(wchar_t));
    if (!p) return NULL;
    wmemcpy(p, s, n + 1);
    return p;
}

static void adoFreeStr(wchar_t** p) { if (p && *p) { free(*p); *p = NULL; } }

typedef struct AdoStr { wchar_t* p; size_t len, cap; } AdoStr;

static void asInit(AdoStr* s) { s->p = NULL; s->len = s->cap = 0; }
static void asFree(AdoStr* s) { if (s->p) free(s->p); s->p = NULL; s->len = s->cap = 0; }
static int asReserve(AdoStr* s, size_t extra) {
    size_t need = s->len + extra + 1;
    if (need <= s->cap) return 1;
    size_t nc = s->cap ? s->cap * 2 : 128;
    while (nc < need) nc *= 2;
    wchar_t* np = (wchar_t*)realloc(s->p, nc * sizeof(wchar_t));
    if (!np) return 0;
    s->p = np; s->cap = nc;
    return 1;
}
static void asAddN(AdoStr* s, const wchar_t* p, size_t n) {
    if (!p || !n) return;
    if (!asReserve(s, n)) return;
    wmemcpy(s->p + s->len, p, n);
    s->len += n;
    s->p[s->len] = 0;
}
static void asAdd(AdoStr* s, const wchar_t* p) {
    if (!p) return;
    asAddN(s, p, wcslen(p));
}
static void asAddChar(AdoStr* s, wchar_t c) { asAddN(s, &c, 1); }
static void asAddFmt(AdoStr* s, const wchar_t* fmt, ...) {
    wchar_t buf[1024];
    va_list ap;
    va_start(ap, fmt);
    int n = _vsnwprintf(buf, 1023, fmt, ap);
    va_end(ap);
    if (n < 0) n = 1023;
    buf[n] = 0;
    asAdd(s, buf);
}
static AdoStr asFrom(const wchar_t* s) { AdoStr a; asInit(&a); asAdd(&a, s); return a; }

// format a Windows VARIANT to text using VB6-ish rules; returns NULL for Null/Empty/missing
static wchar_t* adoVariantToNewStr(const VARIANT* v) {
    if (!v) return NULL;
    switch (v->vt) {
        case VT_EMPTY:
        case VT_NULL:
        case VT_ERROR:
            return NULL;
        case VT_BSTR:
            return adoDup(v->bstrVal ? v->bstrVal : L"");
        case VT_BOOL:
            return adoDup(v->boolVal ? L"True" : L"False");
        case VT_I1: { wchar_t b[32]; _snwprintf(b, 31, L"%d", (int)v->cVal); b[31] = 0; return adoDup(b); }
        case VT_UI1: { wchar_t b[32]; _snwprintf(b, 31, L"%u", (unsigned)v->bVal); b[31] = 0; return adoDup(b); }
        case VT_I2: { wchar_t b[32]; _snwprintf(b, 31, L"%d", (int)v->iVal); b[31] = 0; return adoDup(b); }
        case VT_UI2: { wchar_t b[32]; _snwprintf(b, 31, L"%u", (unsigned)v->uiVal); b[31] = 0; return adoDup(b); }
        case VT_I4: { wchar_t b[32]; _snwprintf(b, 31, L"%ld", (long)v->lVal); b[31] = 0; return adoDup(b); }
        case VT_UI4: { wchar_t b[32]; _snwprintf(b, 31, L"%lu", (unsigned long)v->ulVal); b[31] = 0; return adoDup(b); }
        case VT_INT: { wchar_t b[32]; _snwprintf(b, 31, L"%d", (int)v->intVal); b[31] = 0; return adoDup(b); }
        case VT_UINT: { wchar_t b[32]; _snwprintf(b, 31, L"%u", (unsigned)v->uintVal); b[31] = 0; return adoDup(b); }
        case VT_I8: { wchar_t b[48]; _snwprintf(b, 47, L"%lld", (long long)v->llVal); b[47] = 0; return adoDup(b); }
        case VT_UI8: { wchar_t b[48]; _snwprintf(b, 47, L"%llu", (unsigned long long)v->ullVal); b[47] = 0; return adoDup(b); }
        case VT_R4:
        case VT_R8:
        case VT_DATE: {
            double d = (v->vt == VT_R4) ? (double)v->fltVal : (v->vt == VT_DATE ? v->date : v->dblVal);
            wchar_t b[64];
            if (d == (double)(long long)d && d > -1.0e15 && d < 1.0e15)
                _snwprintf(b, 63, L"%lld", (long long)d);
            else
                _snwprintf(b, 63, L"%.15g", d);
            b[63] = 0;
            return adoDup(b);
        }
        case VT_CY: {
            wchar_t b[64];
            double d = (double)v->cyVal.int64 / 10000.0;
            _snwprintf(b, 63, L"%.4f", d);
            b[63] = 0;
            return adoDup(b);
        }
        case VT_DECIMAL: {
            wchar_t b[64];
            double d = 0;
            // DECIMAL is uncommon in Access; best-effort via VariantChangeType below.
            VARIANT tmp; VariantInit(&tmp);
            if (SUCCEEDED(vb6_ComChangeType(&tmp, v, VT_BSTR))) {
                wchar_t* r = adoDup(tmp.bstrVal ? tmp.bstrVal : L"");
                VariantClear(&tmp);
                return r;
            }
            _snwprintf(b, 63, L"%g", d); b[63] = 0; return adoDup(b);
        }
        case VT_UNKNOWN:
        case VT_DISPATCH:
            return NULL;
        default: {
            VARIANT tmp; VariantInit(&tmp);
            if (SUCCEEDED(vb6_ComChangeType(&tmp, v, VT_BSTR))) {
                wchar_t* r = adoDup(tmp.bstrVal ? tmp.bstrVal : L"");
                VariantClear(&tmp);
                return r;
            }
            return NULL;
        }
    }
}

static long adoArgLong(VARIANT* v, long defVal) {
    if (!v) return defVal;
    switch (v->vt) {
        case VT_I1: return (long)v->cVal;
        case VT_UI1: return (long)v->bVal;
        case VT_I2: return v->iVal;
        case VT_I4: return v->lVal;
        case VT_I8: return (long)v->llVal;
        case VT_UI2: return v->uiVal;
        case VT_UI4: return (long)v->ulVal;
        case VT_R4: return (long)v->fltVal;
        case VT_R8: return (long)v->dblVal;
        case VT_BOOL: return v->boolVal ? -1 : 0;
        case VT_BSTR: return v->bstrVal ? wcstol(v->bstrVal, NULL, 10) : defVal;
        case VT_DECIMAL: {
            VARIANT tmp; VariantInit(&tmp);
            long r = defVal;
            if (SUCCEEDED(VariantChangeType(&tmp, v, 0, VT_I4))) r = tmp.lVal;
            VariantClear(&tmp);
            return r;
        }
        case VT_EMPTY: case VT_NULL: case VT_ERROR: return defVal;
        default: {
            VARIANT tmp; VariantInit(&tmp);
            long r = defVal;
            if (SUCCEEDED(VariantChangeType(&tmp, v, 0, VT_I4))) r = tmp.lVal;
            VariantClear(&tmp);
            return r;
        }
    }
}

static double adoArgDouble(VARIANT* v, double defVal) {
    if (!v) return defVal;
    if (v->vt == VT_R8) return v->dblVal;
    if (v->vt == VT_R4) return v->fltVal;
    if (v->vt == VT_I4) return (double)v->lVal;
    if (v->vt == VT_I2) return (double)v->iVal;
    if (v->vt == VT_BSTR) return v->bstrVal ? wcstod(v->bstrVal, NULL) : defVal;
    if (v->vt == VT_EMPTY || v->vt == VT_NULL || v->vt == VT_ERROR) return defVal;
    VARIANT tmp; VariantInit(&tmp);
    double r = defVal;
    if (SUCCEEDED(VariantChangeType(&tmp, v, 0, VT_R8))) r = tmp.dblVal;
    VariantClear(&tmp);
    return r;
}

static int adoArgIsMissing(VARIANT* v) {
    return !v || v->vt == VT_ERROR || v->vt == VT_EMPTY;
}

static void adoSetEmpty(VARIANT* r) { if (r) { VariantInit(r); r->vt = VT_EMPTY; } }
static void adoSetNull(VARIANT* r) { if (r) { VariantInit(r); r->vt = VT_NULL; } }
static void adoSetInt(VARIANT* r, long v) { if (r) { VariantInit(r); r->vt = VT_I4; r->lVal = v; } }
static void adoSetBool(VARIANT* r, int v) { if (r) { VariantInit(r); r->vt = VT_BOOL; r->boolVal = v ? VARIANT_TRUE : VARIANT_FALSE; } }
static void adoSetDouble(VARIANT* r, double v) { if (r) { VariantInit(r); r->vt = VT_R8; r->dblVal = v; } }
static void adoSetBstr(VARIANT* r, const wchar_t* s) {
    if (!r) return;
    VariantInit(r);
    if (!s) { r->vt = VT_NULL; return; }
    r->vt = VT_BSTR;
    r->bstrVal = SysAllocString(s);
}

static const wchar_t* adoArgStrCached(VARIANT* v, wchar_t** owned) {
    *owned = NULL;
    if (!v || v->vt == VT_EMPTY || v->vt == VT_NULL || v->vt == VT_ERROR) return NULL;
    if (v->vt == VT_BSTR) return v->bstrVal ? v->bstrVal : L"";
    *owned = adoVariantToNewStr(v);
    return *owned ? *owned : L"";
}

// Argument helpers: CALL/GET positional args arrive reversed in DISPPARAMS;
// property PUT (vb6_ComSetPropArg) puts the value in rgvarg[0] and args forward in rgvarg[1..].
static VARIANT* adoArgAt(DISPPARAMS* dp, int pos) {
    if (!dp || !dp->rgvarg || pos < 0 || pos >= (int)dp->cArgs) return NULL;
    return &dp->rgvarg[dp->cArgs - 1 - pos];
}
static VARIANT* adoPutValue(DISPPARAMS* dp) {
    if (!dp || !dp->rgvarg || dp->cArgs < 1) return NULL;
    return &dp->rgvarg[0];
}
static VARIANT* adoPutArg(DISPPARAMS* dp, int pos) {
    if (!dp || !dp->rgvarg || dp->cArgs < (UINT)(pos + 2)) return NULL;
    return &dp->rgvarg[pos + 1];
}

// ---------------------------------------------------------------------------
// ODBC dynamic loader (no import library)
// ---------------------------------------------------------------------------
typedef SQLRETURN (SQL_API *FN_SQLALLOC)(SQLSMALLINT, SQLHANDLE*, SQLHANDLE);
typedef SQLRETURN (SQL_API *FN_SQLFREE)(SQLSMALLINT, SQLHANDLE);
typedef SQLRETURN (SQL_API *FN_SQLDRIVERCONNW)(SQLHDBC, SQLHWND, SQLWCHAR*, SQLSMALLINT,
                                               SQLWCHAR*, SQLSMALLINT, SQLUSMALLINT*, SQLUSMALLINT);
typedef SQLRETURN (SQL_API *FN_SQLDISCONNECT)(SQLHDBC);
typedef SQLRETURN (SQL_API *FN_SQLEXECDIRECTW)(SQLHSTMT, SQLWCHAR*, SQLINTEGER);
typedef SQLRETURN (SQL_API *FN_SQLNUMRESULTCOLS)(SQLHSTMT, SQLSMALLINT*);
typedef SQLRETURN (SQL_API *FN_SQLDESCRIBECOLW)(SQLHSTMT, SQLUSMALLINT, SQLWCHAR*, SQLSMALLINT,
                                                SQLSMALLINT*, SQLSMALLINT*, SQLULEN*, SQLSMALLINT*,
                                                SQLSMALLINT*);
typedef SQLRETURN (SQL_API *FN_SQLFETCH)(SQLHSTMT);
typedef SQLRETURN (SQL_API *FN_SQLGETDATAW)(SQLHSTMT, SQLUSMALLINT, SQLSMALLINT,
                                            SQLPOINTER, SQLLEN, SQLLEN*);
typedef SQLRETURN (SQL_API *FN_SQLCLOSECURSOR)(SQLHSTMT);
typedef SQLRETURN (SQL_API *FN_SQLSETCONNECTATTR)(SQLHDBC, SQLINTEGER, SQLPOINTER, SQLINTEGER);
typedef SQLRETURN (SQL_API *FN_SQLSETSTMTATTR)(SQLHSTMT, SQLINTEGER, SQLPOINTER, SQLINTEGER);
typedef SQLRETURN (SQL_API *FN_SQLSETENVATTR)(SQLHENV, SQLINTEGER, SQLPOINTER, SQLINTEGER);
typedef SQLRETURN (SQL_API *FN_SQLROWCOUNT)(SQLHSTMT, SQLLEN*);
typedef SQLRETURN (SQL_API *FN_SQLGETDIAGRECW)(SQLSMALLINT, SQLHANDLE, SQLSMALLINT, SQLWCHAR*,
                                               SQLINTEGER*, SQLWCHAR*, SQLSMALLINT, SQLSMALLINT*);

static HMODULE g_adoOdbcLib;
static FN_SQLALLOC         A_SQLAllocHandle;
static FN_SQLFREE          A_SQLFreeHandle;
static FN_SQLDRIVERCONNW   A_SQLDriverConnectW;
static FN_SQLDISCONNECT    A_SQLDisconnect;
static FN_SQLEXECDIRECTW   A_SQLExecDirectW;
static FN_SQLNUMRESULTCOLS A_SQLNumResultCols;
static FN_SQLDESCRIBECOLW  A_SQLDescribeColW;
static FN_SQLFETCH         A_SQLFetch;
static FN_SQLGETDATAW      A_SQLGetData;
static FN_SQLCLOSECURSOR   A_SQLCloseCursor;
static FN_SQLSETCONNECTATTR A_SQLSetConnectAttrW;
static FN_SQLSETSTMTATTR   A_SQLSetStmtAttr;
static FN_SQLSETENVATTR    A_SQLSetEnvAttr;
static FN_SQLROWCOUNT      A_SQLRowCount;
static FN_SQLGETDIAGRECW   A_SQLGetDiagRecW;

static int adoLoadOdbc(void) {
    if (g_adoOdbcLib) return 1;
    g_adoOdbcLib = LoadLibraryW(L"odbc32.dll");
    if (!g_adoOdbcLib) return 0;
    #define ADO_ODBC_GET(name) A_##name = (void*)GetProcAddress(g_adoOdbcLib, #name); \
        if (!A_##name) { if (adoTrace()) fprintf(stderr, "[ADO] missing %s\n", #name); return 0; }
    ADO_ODBC_GET(SQLAllocHandle)
    ADO_ODBC_GET(SQLFreeHandle)
    ADO_ODBC_GET(SQLDriverConnectW)
    ADO_ODBC_GET(SQLDisconnect)
    ADO_ODBC_GET(SQLExecDirectW)
    ADO_ODBC_GET(SQLNumResultCols)
    ADO_ODBC_GET(SQLDescribeColW)
    ADO_ODBC_GET(SQLFetch)
    ADO_ODBC_GET(SQLGetData)
    ADO_ODBC_GET(SQLCloseCursor)
    ADO_ODBC_GET(SQLSetConnectAttrW)
    ADO_ODBC_GET(SQLSetStmtAttr)
    ADO_ODBC_GET(SQLSetEnvAttr)
    ADO_ODBC_GET(SQLRowCount)
    ADO_ODBC_GET(SQLGetDiagRecW)
    #undef ADO_ODBC_GET
    return 1;
}

static void adoOdbcDiag(SQLSMALLINT type, SQLHANDLE h, const wchar_t* where) {
    if (!adoTrace() || !A_SQLGetDiagRecW || !h) return;
    wchar_t state[32], msg[512];
    SQLINTEGER native = 0;
    SQLSMALLINT len = 0;
    for (SQLSMALLINT rec = 1; rec <= 3; rec++) {
        if (A_SQLGetDiagRecW(type, h, rec, state, &native, msg, 511, &len) != SQL_SUCCESS) break;
        state[31] = msg[511] = 0;
        fwprintf(stderr, L"[ADO] %ls: %ls (%ld, %ls)\n", where, msg, (long)native, state);
    }
    fflush(stderr);
}

// ---------------------------------------------------------------------------
// Object data structures
// ---------------------------------------------------------------------------
typedef struct AdoErrorInfo {
    long number;
    wchar_t desc[512];
    wchar_t source[256];
    wchar_t sqlstate[32];
} AdoErrorInfo;

typedef struct AdoConnection {
    AdoObj base;
    wchar_t connStr[2048];
    wchar_t provider[128];
    int state;                   // 0 closed, 1 open
    int cursorLocation;
    int mode;
    int commandTimeout;
    int connectionTimeout;
    SQLHENV hEnv;
    SQLHDBC hDbc;
    AdoErrorInfo* errors;
    int errCount, errCap;
    AdoObj* errorsCache;
    AdoObj* propsCache;
} AdoConnection;

typedef struct AdoCol {
    wchar_t* name;
    int type;
    long definedSize;
    long attributes;
} AdoCol;

typedef struct AdoRow {
    wchar_t** cells;             // NULL cell == SQL NULL
    wchar_t** orig;              // snapshot for UPDATE/DELETE WHERE
    int isNew;                   // created by AddNew
    int inserted;                // INSERT already executed
} AdoRow;

typedef struct AdoRecordset {
    AdoObj base;
    AdoObj* conn;                // AddRef'd connection (or NULL)
    wchar_t* source;
    wchar_t* table;
    wchar_t* filter;
    wchar_t* sort;
    int state;                   // 0 closed, 1 open
    int cursorType;
    int lockType;
    int cursorLocation;
    int editMode;                // 0 none, 1 in progress, 2 add
    int maxRecords;
    int pageSize;
    int pageCount;
    int absPage;
    AdoCol* cols;
    int colCount, colCap;
    AdoRow* rows;
    int rowCount, rowCap;
    int curRow;                  // -1 BOF, rowCount EOF
    AdoObj* fieldsCache;
    AdoObj** fieldCache;
    int fieldCacheCap;
    AdoObj* propsCache;
} AdoRecordset;

typedef struct AdoParamInfo {
    wchar_t name[128];
    int type;
    int direction;
    long size;
    int precision;
    int numericScale;
    wchar_t* value;
} AdoParamInfo;

typedef struct AdoCommand {
    AdoObj base;
    AdoObj* activeConn;
    wchar_t* commandText;
    int commandType;
    int commandTimeout;
    int prepared;
    int state;
    AdoParamInfo* params;
    int paramCount, paramCap;
    AdoObj* paramsCache;
    AdoObj** paramObjs;
    int paramObjCap;
    AdoObj* propsCache;
} AdoCommand;

typedef struct AdoStream {
    AdoObj base;
    int type;                    // 1 binary, 2 text
    int charset;                 // 1200 UTF-16LE, 65001 UTF-8, 936 GBK
    int state;
    int mode;
    int lineSeparator;
    int eos;
    wchar_t* path;
    unsigned char* data;
    size_t size, cap, pos;
    AdoObj* propsCache;
} AdoStream;

typedef struct AdoFields {
    AdoObj base;
    AdoObj* propsCache;
} AdoFields;

typedef struct AdoField { AdoObj base; AdoObj* propsCache; } AdoField;
typedef struct AdoErrors { AdoObj base; } AdoErrors;
typedef struct AdoError { AdoObj base; } AdoError;
typedef struct AdoParams { AdoObj base; AdoObj* propsCache; } AdoParams;
typedef struct AdoParam { AdoObj base; } AdoParam;
typedef struct AdoProps { AdoObj base; } AdoProps;
typedef struct AdoProp { AdoObj base; } AdoProp;

static size_t adoObjSize(int kind) {
    switch (kind) {
        case ADO_K_CONN:    return sizeof(AdoConnection);
        case ADO_K_RS:
        case ADO_K_RECORD:  return sizeof(AdoRecordset);
        case ADO_K_FIELDS:  return sizeof(AdoFields);
        case ADO_K_FIELD:   return sizeof(AdoField);
        case ADO_K_COMMAND: return sizeof(AdoCommand);
        case ADO_K_PARAMS:  return sizeof(AdoParams);
        case ADO_K_PARAM:   return sizeof(AdoParam);
        case ADO_K_ERRORS:  return sizeof(AdoErrors);
        case ADO_K_ERROR:   return sizeof(AdoError);
        case ADO_K_PROPS:   return sizeof(AdoProps);
        case ADO_K_PROP:    return sizeof(AdoProp);
        case ADO_K_STREAM:  return sizeof(AdoStream);
        default:            return sizeof(AdoObj);
    }
}

static AdoConnection* adoConnOf(AdoObj* o) { return (o && o->kind == ADO_K_CONN) ? (AdoConnection*)o : NULL; }
static AdoRecordset* adoRsOf(AdoObj* o) { return (o && adoIsRsKind(o->kind)) ? (AdoRecordset*)o : NULL; }
static AdoCommand* adoCmdOf(AdoObj* o) { return (o && o->kind == ADO_K_COMMAND) ? (AdoCommand*)o : NULL; }
static AdoStream* adoStreamOf(AdoObj* o) { return (o && o->kind == ADO_K_STREAM) ? (AdoStream*)o : NULL; }

static AdoRecordset* adoFieldRs(AdoObj* field) {
    return (field && field->kind == ADO_K_FIELD) ? adoRsOf(field->owner) : NULL;
}
static AdoRecordset* adoFieldsRs(AdoObj* fields) {
    return (fields && fields->kind == ADO_K_FIELDS) ? adoRsOf(fields->owner) : NULL;
}
static AdoCommand* adoParamsCmd(AdoObj* params) {
    return (params && params->kind == ADO_K_PARAMS) ? adoCmdOf(params->owner) : NULL;
}
static AdoCommand* adoParamCmd(AdoObj* param) {
    return (param && param->kind == ADO_K_PARAM) ? adoCmdOf(param->owner) : NULL;
}
static AdoConnection* adoErrorsConn(AdoObj* errs) {
    return (errs && errs->kind == ADO_K_ERRORS) ? adoConnOf(errs->owner) : NULL;
}
static AdoConnection* adoErrorConn(AdoObj* err) {
    return (err && err->kind == ADO_K_ERROR) ? adoConnOf(err->owner) : NULL;
}

// ---------------------------------------------------------------------------
// Recordset helpers
// ---------------------------------------------------------------------------
static void adoColFree(AdoCol* c) { if (c) { adoFreeStr(&c->name); c->type = 0; c->definedSize = 0; c->attributes = 0; } }
static void adoRowFree(AdoRow* r, int colCount) {
    if (!r) return;
    if (r->cells) {
        for (int i = 0; i < colCount; i++) adoFreeStr(&r->cells[i]);
        free(r->cells);
    }
    if (r->orig) {
        for (int i = 0; i < colCount; i++) adoFreeStr(&r->orig[i]);
        free(r->orig);
    }
    memset(r, 0, sizeof(*r));
}

static void adoRsDestroyFieldCache(AdoRecordset* rs) {
    if (rs->fieldCache) {
        for (int i = 0; i < rs->fieldCacheCap; i++) {
            if (rs->fieldCache[i]) {
                AdoObj* x = rs->fieldCache[i];
                if (x->ownerPinned) adoUnpinOwner(x);
                x->persistent = 0;
                x->ref = 0;
                adoFreeObj(x);
            }
        }
        free(rs->fieldCache);
        rs->fieldCache = NULL;
    }
    rs->fieldCacheCap = 0;
    if (rs->fieldsCache) {
        AdoObj* f = rs->fieldsCache;
        rs->fieldsCache = NULL;
        if (f->ownerPinned) adoUnpinOwner(f);
        f->persistent = 0; f->ref = 0;
        adoFreeObj(f);
    }
}

static void adoRsClearData(AdoRecordset* rs, int clearCols) {
    if (!rs) return;
    for (int i = 0; i < rs->rowCount; i++) adoRowFree(&rs->rows[i], rs->colCount);
    free(rs->rows); rs->rows = NULL; rs->rowCount = rs->rowCap = 0;
    rs->curRow = 0;
    if (clearCols) {
        for (int i = 0; i < rs->colCount; i++) adoColFree(&rs->cols[i]);
        free(rs->cols); rs->cols = NULL; rs->colCount = rs->colCap = 0;
        adoRsDestroyFieldCache(rs);
    }
}

static int adoRsEnsureColCap(AdoRecordset* rs, int need) {
    if (need <= rs->colCap) return 1;
    int nc = rs->colCap ? rs->colCap * 2 : 8;
    while (nc < need) nc *= 2;
    AdoCol* p = (AdoCol*)realloc(rs->cols, (size_t)nc * sizeof(AdoCol));
    if (!p) return 0;
    memset(p + rs->colCap, 0, (size_t)(nc - rs->colCap) * sizeof(AdoCol));
    rs->cols = p; rs->colCap = nc;
    return 1;
}

static int adoRsAddCol(AdoRecordset* rs, const wchar_t* name, int type, long size, long attrs) {
    if (!adoRsEnsureColCap(rs, rs->colCount + 1)) return -1;
    int idx = rs->colCount++;
    rs->cols[idx].name = adoDup(name && *name ? name : L"Column");
    rs->cols[idx].type = type ? type : 202;
    rs->cols[idx].definedSize = size;
    rs->cols[idx].attributes = attrs;
    return idx;
}

static int adoRsEnsureFieldCache(AdoRecordset* rs, int need) {
    if (need <= rs->fieldCacheCap) return 1;
    int nc = rs->fieldCacheCap ? rs->fieldCacheCap * 2 : 8;
    while (nc < need) nc *= 2;
    AdoObj** p = (AdoObj**)realloc(rs->fieldCache, (size_t)nc * sizeof(AdoObj*));
    if (!p) return 0;
    memset(p + rs->fieldCacheCap, 0, (size_t)(nc - rs->fieldCacheCap) * sizeof(AdoObj*));
    rs->fieldCache = p; rs->fieldCacheCap = nc;
    return 1;
}

static int adoFindCol(AdoRecordset* rs, const wchar_t* name) {
    if (!rs || !name) return -1;
    for (int i = 0; i < rs->colCount; i++)
        if (rs->cols[i].name && _wcsicmp(rs->cols[i].name, name) == 0) return i;
    return -1;
}

static int adoArgToFieldIndex(AdoRecordset* rs, VARIANT* v) {
    if (!rs || !v) return -1;
    if (v->vt == VT_BSTR && v->bstrVal) {
        int idx = adoFindCol(rs, v->bstrVal);
        if (idx >= 0) return idx;
        wchar_t* end = NULL;
        long n = wcstol(v->bstrVal, &end, 10);
        if (end && *end == 0 && n >= 0 && n < rs->colCount) return (int)n;
        return -1;
    }
    long idx = adoArgLong(v, -1);
    if (idx >= 0 && idx < rs->colCount) return (int)idx;
    return -1;
}

static AdoObj* adoRsGetFieldObj(AdoRecordset* rs, int idx) {
    if (!rs || idx < 0 || idx >= rs->colCount) return NULL;
    if (!adoRsEnsureFieldCache(rs, rs->colCount)) return NULL;
    if (!rs->fieldCache[idx]) {
        AdoObj* f = adoNewObj(ADO_K_FIELD, 1);
        if (!f) return NULL;
        f->owner = (AdoObj*)rs;
        f->index = idx;
        rs->fieldCache[idx] = f;
        vb6_ComRememberProgID(f, L"ADODB.Field");
    }
    return rs->fieldCache[idx];
}

static AdoObj* adoRsGetFieldsObj(AdoRecordset* rs) {
    if (!rs) return NULL;
    if (!rs->fieldsCache) {
        AdoObj* f = adoNewObj(ADO_K_FIELDS, 1);
        if (!f) return NULL;
        f->owner = (AdoObj*)rs;
        rs->fieldsCache = f;
        vb6_ComRememberProgID(f, L"ADODB.Fields");
    }
    return rs->fieldsCache;
}

static int adoRsEnsureRowCap(AdoRecordset* rs, int need) {
    if (need <= rs->rowCap) return 1;
    int nc = rs->rowCap ? rs->rowCap * 2 : 16;
    while (nc < need) nc *= 2;
    AdoRow* p = (AdoRow*)realloc(rs->rows, (size_t)nc * sizeof(AdoRow));
    if (!p) return 0;
    memset(p + rs->rowCap, 0, (size_t)(nc - rs->rowCap) * sizeof(AdoRow));
    rs->rows = p; rs->rowCap = nc;
    return 1;
}

static int adoRsAppendRow(AdoRecordset* rs, int isNew) {
    if (!adoRsEnsureRowCap(rs, rs->rowCount + 1)) return -1;
    int r = rs->rowCount++;
    memset(&rs->rows[r], 0, sizeof(AdoRow));
    rs->rows[r].isNew = isNew;
    rs->rows[r].inserted = isNew ? 0 : 1;
    rs->rows[r].cells = (wchar_t**)calloc((size_t)(rs->colCount ? rs->colCount : 1), sizeof(wchar_t*));
    rs->rows[r].orig = (wchar_t**)calloc((size_t)(rs->colCount ? rs->colCount : 1), sizeof(wchar_t*));
    return r;
}

static void adoRsCopyOrigFromCells(AdoRecordset* rs, AdoRow* row) {
    for (int c = 0; c < rs->colCount; c++) {
        adoFreeStr(&row->orig[c]);
        row->orig[c] = adoDup(row->cells[c]);
    }
}

static int adoRsSetCell(AdoRecordset* rs, int rowIdx, int col, const wchar_t* val) {
    if (!rs || rowIdx < 0 || rowIdx >= rs->rowCount || col < 0 || col >= rs->colCount) return 0;
    AdoRow* row = &rs->rows[rowIdx];
    adoFreeStr(&row->cells[col]);
    row->cells[col] = val ? adoDup(val) : NULL;
    if (rs->editMode) rs->editMode = (rs->editMode == 2) ? 2 : 1;
    return 1;
}

static int adoRsSetCellVariant(AdoRecordset* rs, int col, VARIANT* v) {
    if (!rs || col < 0 || col >= rs->colCount) return 0;
    if (rs->rowCount == 0 || rs->curRow < 0 || rs->curRow >= rs->rowCount) {
        // ADO requires AddNew/Edit; be forgiving and create a fresh row when offline.
        if (rs->state && rs->rowCount == 0) {
            rs->curRow = adoRsAppendRow(rs, 1);
            rs->editMode = 2;
        } else return 0;
    }
    wchar_t* s = adoVariantToNewStr(v);
    int ok = adoRsSetCell(rs, rs->curRow, col, s);
    if (s) free(s);
    return ok;
}

// ---------------------------------------------------------------------------
// ODBC connection / query / writeback
// ---------------------------------------------------------------------------
static int adoConnValue(const wchar_t* conn, const wchar_t* key, wchar_t* out, int cap) {
    const wchar_t* p = conn;
    size_t klen = wcslen(key);
    if (cap <= 0) return 0;
    out[0] = 0;
    while (p && *p) {
        const wchar_t* seg = p;
        const wchar_t* eq;
        const wchar_t* end;
        int inq = 0;
        while (*p && (inq || *p != L';')) {
            if (*p == L'"') inq = !inq;
            p++;
        }
        end = p;
        eq = seg;
        while (eq < end && *eq != L'=') eq++;
        if (eq < end) {
            size_t n = (size_t)(eq - seg);
            while (n && *seg == L' ') { seg++; n--; }
            while (n && seg[n - 1] == L' ') n--;
            if (n == klen && _wcsnicmp(seg, key, klen) == 0) {
                const wchar_t* v = eq + 1;
                const wchar_t* ve = end;
                int j = 0;
                while (v < ve && *v == L' ') v++;
                while (ve > v && ve[-1] == L' ') ve--;
                if (ve - v >= 2 && *v == L'"' && ve[-1] == L'"') { v++; ve--; }
                for (; v < ve && j < cap - 1; v++) out[j++] = *v;
                out[j] = 0;
                return j > 0;
            }
        }
        if (*p == L';') p++;
    }
    return 0;
}

static int adoConnIsAccess(const wchar_t* provider) {
    if (!provider || !*provider) return 0;
    return _wcsnicmp(provider, L"Microsoft.Jet.OLEDB", 19) == 0 ||
           _wcsnicmp(provider, L"Microsoft.ACE.OLEDB", 19) == 0 ||
           wcsstr(provider, L"Jet.OLEDB") || wcsstr(provider, L"ACE.OLEDB");
}

static int adoConnOpenString(AdoConnection* c, const wchar_t* connStr) {
    if (!c) return 0;
    if (!adoLoadOdbc()) return 0;
    if (!connStr) connStr = L"";
    if (c->hDbc) {
        A_SQLDisconnect(c->hDbc);
        A_SQLFreeHandle(SQL_HANDLE_DBC, c->hDbc);
        c->hDbc = NULL;
    }
    if (c->hEnv) { A_SQLFreeHandle(SQL_HANDLE_ENV, c->hEnv); c->hEnv = NULL; }
    c->state = 0;

    if (A_SQLAllocHandle(SQL_HANDLE_ENV, SQL_NULL_HANDLE, &c->hEnv) != SQL_SUCCESS) return 0;
    A_SQLSetEnvAttr(c->hEnv, SQL_ATTR_ODBC_VERSION, (SQLPOINTER)(uintptr_t)SQL_OV_ODBC3, 0);
    if (A_SQLAllocHandle(SQL_HANDLE_DBC, c->hEnv, &c->hDbc) != SQL_SUCCESS) {
        A_SQLFreeHandle(SQL_HANDLE_ENV, c->hEnv); c->hEnv = NULL; return 0;
    }

    wchar_t cands[6][4096];
    int nc = 0;
    wchar_t provider[128], src[1024], ext[256], pwd[256], user[128], pass[128], catalog[256], server[256];
    provider[0] = src[0] = ext[0] = pwd[0] = user[0] = pass[0] = catalog[0] = server[0] = 0;
    adoConnValue(connStr, L"Provider", provider, 128);
    adoConnValue(connStr, L"Data Source", src, 1024);
    adoConnValue(connStr, L"Extended Properties", ext, 256);
    adoConnValue(connStr, L"Jet OLEDB:Database Password", pwd, 256);
    if (!pwd[0]) adoConnValue(connStr, L"Database Password", pwd, 256);
    if (!pwd[0]) adoConnValue(connStr, L"Password", pwd, 256);
    adoConnValue(connStr, L"User ID", user, 128);
    if (!user[0]) adoConnValue(connStr, L"UID", user, 128);
    adoConnValue(connStr, L"Initial Catalog", catalog, 256);
    if (!catalog[0]) adoConnValue(connStr, L"Database", catalog, 256);
    adoConnValue(connStr, L"Server", server, 256);
    if (!server[0]) adoConnValue(connStr, L"Data Source", server, 256);
    wcsncpy(c->provider, provider, 127); c->provider[127] = 0;

    // already ODBC?
    {
        const wchar_t* p = connStr;
        while (*p == L' ') p++;
        if (_wcsnicmp(p, L"Driver=", 7) == 0 || _wcsnicmp(p, L"DSN=", 4) == 0 ||
            _wcsnicmp(p, L"FILEDSN=", 8) == 0) {
            _snwprintf(cands[nc++], 4095, L"%ls", p);
        }
    }
    if (nc == 0 && adoConnIsAccess(provider) && src[0]) {
        wchar_t tail[512];
        tail[0] = 0;
        if (pwd[0]) _snwprintf(tail, 511, L";PWD=%ls", pwd);
        const wchar_t* drivers[4] = {
            L"Microsoft Access Driver (*.mdb, *.accdb)",
            L"Microsoft Access Driver (*.mdb)",
            L"Driver do Microsoft Access (*.mdb)",
            L"Microsoft Access Driver (*.mdb, *.accdb)"
        };
        for (int i = 0; i < 4 && nc < 5; i++) {
            _snwprintf(cands[nc++], 4095, L"Driver={%ls};Dbq=%ls%ls", drivers[i], src, tail);
        }
    } else if (nc == 0 && src[0] &&
               (wcsstr(ext, L"text") || wcsstr(ext, L"Text") || wcsstr(ext, L"TEXT") ||
                wcsstr(ext, L"csv") || wcsstr(ext, L"CSV"))) {
        int hdr = 1;
        if (wcsstr(ext, L"HDR=No") || wcsstr(ext, L"HDR=no")) hdr = 0;
        _snwprintf(cands[nc++], 4095,
                   L"Driver={Microsoft Access Text Driver (*.txt, *.csv)};DefaultDir=%ls;Extensions=csv,txt;HDR=%ls;FMT=Delimited",
                   src, hdr ? L"Yes" : L"No");
        _snwprintf(cands[nc++], 4095,
                   L"Driver={Microsoft Text Driver (*.txt; *.csv)};DefaultDir=%ls;Extensions=csv,txt;HDR=%ls;FMT=Delimited",
                   src, hdr ? L"Yes" : L"No");
    } else if (nc == 0 && (wcsstr(provider, L"SQLOLEDB") || wcsstr(provider, L"SQLNCLI") ||
                           wcsstr(provider, L"MSOLEDBSQL") || wcsstr(provider, L"SQL Server")) && src[0]) {
        _snwprintf(cands[nc++], 4095,
                   L"Driver={ODBC Driver 17 for SQL Server};Server=%ls;Database=%ls;UID=%ls;PWD=%ls",
                   server, catalog, user, pass);
        _snwprintf(cands[nc++], 4095,
                   L"Driver={SQL Server};Server=%ls;Database=%ls;UID=%ls;PWD=%ls",
                   server, catalog, user, pass);
    } else if (nc == 0 && connStr[0] && wcschr(connStr, L'=')) {
        _snwprintf(cands[nc++], 4095, L"%ls", connStr);
    }

    if (nc == 0) {
        if (adoTrace()) fprintf(stderr, "[ADO] unsupported connection string: %ls\n", connStr);
        A_SQLFreeHandle(SQL_HANDLE_DBC, c->hDbc); c->hDbc = NULL;
        A_SQLFreeHandle(SQL_HANDLE_ENV, c->hEnv); c->hEnv = NULL;
        return 0;
    }
    for (int i = 0; i < nc; i++) {
        SQLWCHAR out[1024];
        SQLSMALLINT outLen = 0;
        SQLRETURN rc = A_SQLDriverConnectW(c->hDbc, NULL, (SQLWCHAR*)cands[i], (SQLSMALLINT)wcslen(cands[i]),
                                           out, 1023, &outLen, SQL_DRIVER_NOPROMPT);
        if (rc == SQL_SUCCESS || rc == SQL_SUCCESS_WITH_INFO) {
            if (adoTrace()) fwprintf(stderr, L"[ADO] connected: %ls\n", cands[i]);
            c->state = 1;
            wcsncpy(c->connStr, connStr, 2047); c->connStr[2047] = 0;
            return 1;
        }
        if (adoTrace()) fwprintf(stderr, L"[ADO] connect failed: %ls\n", cands[i]);
        adoOdbcDiag(SQL_HANDLE_DBC, c->hDbc, L"SQLDriverConnect");
    }
    A_SQLFreeHandle(SQL_HANDLE_DBC, c->hDbc); c->hDbc = NULL;
    A_SQLFreeHandle(SQL_HANDLE_ENV, c->hEnv); c->hEnv = NULL;
    return 0;
}

static int adoConnExecSql(AdoConnection* c, const wchar_t* sql, long* affected) {
    if (!c || c->state != 1 || !c->hDbc || !sql) return 0;
    SQLHSTMT h = NULL;
    if (A_SQLAllocHandle(SQL_HANDLE_STMT, c->hDbc, &h) != SQL_SUCCESS) return 0;
    SQLRETURN rc = A_SQLExecDirectW(h, (SQLWCHAR*)sql, SQL_NTS);
    int ok = (rc == SQL_SUCCESS || rc == SQL_SUCCESS_WITH_INFO || rc == SQL_NO_DATA);
    if (!ok) {
        if (adoTrace()) fwprintf(stderr, L"[ADO] exec failed: %ls\n", sql);
        adoOdbcDiag(SQL_HANDLE_STMT, h, L"SQLExecDirect");
    } else if (affected) {
        SQLLEN n = 0;
        A_SQLRowCount(h, &n);
        *affected = (long)n;
    }
    A_SQLFreeHandle(SQL_HANDLE_STMT, h);
    return ok;
}

static wchar_t* adoExtractTable(const wchar_t* sql) {
    if (!sql) return NULL;
    const wchar_t* p = sql;
    while (*p == L' ' || *p == L'\t' || *p == L'\r' || *p == L'\n') p++;
    if (_wcsnicmp(p, L"select", 6) == 0) {
        const wchar_t* q = p + 6;
        int found = 0;
        while (*q) {
            if ((q == p + 6 || q[-1] == L' ' || q[-1] == L'\t' || q[-1] == L'\r' || q[-1] == L'\n') &&
                _wcsnicmp(q, L"from", 4) == 0 &&
                (q[4] == L' ' || q[4] == L'\t' || q[4] == L'\r' || q[4] == L'\n')) {
                q += 4; found = 1; break;
            }
            q++;
        }
        if (!found) return NULL;
        while (*q == L' ' || *q == L'\t' || *q == L'\r' || *q == L'\n') q++;
        if (*q == L'(') return NULL;
        AdoStr s; asInit(&s);
        if (*q == L'[') {
            q++;
            while (*q && *q != L']') { asAddChar(&s, *q++); }
        } else if (*q == L'"' || *q == L'`') {
            wchar_t qc = *q++;
            while (*q && *q != qc) { asAddChar(&s, *q++); }
        } else {
            while (*q && *q != L' ' && *q != L'\t' && *q != L'\r' && *q != L'\n' &&
                   *q != L',' && *q != L';' && *q != L'(') {
                asAddChar(&s, *q++);
            }
        }
        if (s.len == 0) { asFree(&s); return NULL; }
        wchar_t* r = adoDup(s.p);
        asFree(&s);
        return r;
    }
    // plain table name
    AdoStr s; asInit(&s);
    if (*p == L'[') {
        p++;
        while (*p && *p != L']') asAddChar(&s, *p++);
    } else {
        while (*p && *p != L' ' && *p != L'\t' && *p != L'\r' && *p != L'\n' && *p != L';') asAddChar(&s, *p++);
        if (s.len >= 2 && s.p[0] == L'"' && s.p[s.len - 1] == L'"') {
            wmemmove(s.p, s.p + 1, s.len - 2); s.len -= 2; s.p[s.len] = 0;
        }
    }
    wchar_t* r = s.len ? adoDup(s.p) : NULL;
    asFree(&s);
    return r;
}

static void adoRsSetSource(AdoRecordset* rs, const wchar_t* src) {
    adoFreeStr(&rs->source);
    adoFreeStr(&rs->table);
    rs->source = adoDup(src ? src : L"");
    if (src && *src) rs->table = adoExtractTable(src);
}

static int adoConnQuery(AdoConnection* c, const wchar_t* sql, AdoRecordset* rs) {
    if (!c || c->state != 1 || !c->hDbc || !sql || !rs) return 0;
    SQLHSTMT h = NULL;
    if (A_SQLAllocHandle(SQL_HANDLE_STMT, c->hDbc, &h) != SQL_SUCCESS) return 0;
    SQLRETURN rc = A_SQLExecDirectW(h, (SQLWCHAR*)sql, SQL_NTS);
    if (rc != SQL_SUCCESS && rc != SQL_SUCCESS_WITH_INFO && rc != SQL_NO_DATA) {
        if (adoTrace()) fwprintf(stderr, L"[ADO] query failed: %ls\n", sql);
        adoOdbcDiag(SQL_HANDLE_STMT, h, L"SQLExecDirect");
        A_SQLFreeHandle(SQL_HANDLE_STMT, h);
        return 0;
    }
    SQLSMALLINT ncols = 0;
    A_SQLNumResultCols(h, &ncols);
    adoRsClearData(rs, 1);
    for (SQLSMALLINT i = 1; i <= ncols; i++) {
        SQLWCHAR name[256];
        SQLSMALLINT nameLen = 0, dataType = 0, decDigits = 0, nullable = 0;
        SQLULEN colSize = 0;
        name[0] = 0;
        A_SQLDescribeColW(h, (SQLUSMALLINT)i, name, 255, &nameLen, &dataType, &colSize, &decDigits, &nullable);
        name[255] = 0;
        if (!name[0]) _snwprintf(name, 255, L"Column%u", (unsigned)i);
        int size = (int)(colSize > 0 && colSize < 100000000 ? colSize : 255);
        int idx = adoRsAddCol(rs, name, (int)dataType, size, 0);
        if (idx < 0) break;
    }
    while (1) {
        rc = A_SQLFetch(h);
        if (rc != SQL_SUCCESS && rc != SQL_SUCCESS_WITH_INFO) break;
        int r = adoRsAppendRow(rs, 0);
        if (r < 0) break;
        AdoRow* row = &rs->rows[r];
        for (int ci = 0; ci < rs->colCount; ci++) {
            SQLWCHAR buf[4096];
            SQLLEN ind = 0;
            buf[0] = 0;
            SQLRETURN grc = A_SQLGetData(h, (SQLUSMALLINT)(ci + 1), SQL_C_WCHAR,
                                         buf, (SQLLEN)((sizeof(buf) / sizeof(SQLWCHAR) - 1) * sizeof(SQLWCHAR)), &ind);
            if (grc == SQL_SUCCESS || grc == SQL_SUCCESS_WITH_INFO) {
                if (ind == SQL_NULL_DATA) {
                    row->cells[ci] = NULL;
                } else {
                    buf[4095] = 0;
                    // if truncated, absorb remaining chunks into a dynamic buffer
                    size_t blen = wcslen(buf);
                    if (grc == SQL_SUCCESS_WITH_INFO && ind > (SQLLEN)(blen * sizeof(SQLWCHAR))) {
                        AdoStr s; asInit(&s); asAdd(&s, buf);
                        while (1) {
                            SQLWCHAR chunk[2048];
                            SQLLEN ind2 = 0;
                            chunk[0] = 0;
                            SQLRETURN r2 = A_SQLGetData(h, (SQLUSMALLINT)(ci + 1), SQL_C_WCHAR, chunk,
                                                        (SQLLEN)((sizeof(chunk) / sizeof(SQLWCHAR) - 1) * sizeof(SQLWCHAR)), &ind2);
                            if (r2 != SQL_SUCCESS && r2 != SQL_SUCCESS_WITH_INFO) break;
                            chunk[2047] = 0;
                            asAdd(&s, chunk);
                            if (r2 == SQL_SUCCESS) break;
                        }
                        row->cells[ci] = adoDup(s.p ? s.p : L"");
                        asFree(&s);
                    } else {
                        row->cells[ci] = adoDup(buf);
                    }
                }
            } else if (grc == SQL_NO_DATA) {
                row->cells[ci] = NULL;
            } else {
                row->cells[ci] = adoDup(L"");
            }
            row->orig[ci] = adoDup(row->cells[ci]);
        }
    }
    A_SQLCloseCursor(h);
    A_SQLFreeHandle(SQL_HANDLE_STMT, h);
    rs->state = 1;
    rs->curRow = 0;
    rs->editMode = 0;
    return 1;
}

static void adoStrAddSqlLiteral(AdoStr* s, const wchar_t* val);
static void adoStrAddSqlLiteral(AdoStr* s, const wchar_t* val) {
    if (!val) { asAdd(s, L"NULL"); return; }
    asAddChar(s, L'\'');
    for (const wchar_t* p = val; *p; p++) {
        if (*p == L'\'') asAddChar(s, L'\'');
        asAddChar(s, *p);
    }
    asAddChar(s, L'\'');
}

static int adoColIsNumericType(int t) {
    switch (t) {
        case 2: case 3: case 4: case 5: case 6: case 11: case 14:
        case 16: case 17: case 18: case 19: case 20: case 21: case 131:
            return 1;
        default: return 0;
    }
}
static int adoStrLooksNumeric(const wchar_t* v) {
    if (!v || !*v) return 0;
    const wchar_t* p = v;
    if (*p == L'-' || *p == L'+') p++;
    int digits = 0;
    while (*p >= L'0' && *p <= L'9') { p++; digits++; }
    if (*p == L'.') {
        p++;
        while (*p >= L'0' && *p <= L'9') { p++; digits++; }
    }
    if (digits == 0) return 0;
    if (*p == L'e' || *p == L'E') {
        p++;
        if (*p == L'-' || *p == L'+') p++;
        int ed = 0;
        while (*p >= L'0' && *p <= L'9') { p++; ed++; }
        if (ed == 0) return 0;
    }
    while (*p == L' ') p++;
    return *p == 0;
}
static void adoStrAddSqlValue(AdoStr* s, const AdoCol* col, const wchar_t* val) {
    if (!val) { asAdd(s, L"NULL"); return; }
    if (col && adoColIsNumericType(col->type) && adoStrLooksNumeric(val)) {
        asAdd(s, val);
        return;
    }
    adoStrAddSqlLiteral(s, val);
}

static void adoStrAddSqlIdent(AdoStr* s, const wchar_t* name) {
    asAddChar(s, L'[');
    for (const wchar_t* p = name; p && *p; p++) {
        if (*p == L']') asAdd(s, L"]]");
        else asAddChar(s, *p);
    }
    asAddChar(s, L']');
}

static void adoRsAddWhereOrig(AdoStr* s, AdoRecordset* rs, AdoRow* row) {
    int any = 0;
    for (int c = 0; c < rs->colCount; c++) {
        if (!rs->cols[c].name) continue;
        if (any) asAdd(s, L" AND ");
        adoStrAddSqlIdent(s, rs->cols[c].name);
        if (!row->orig || row->orig[c] == NULL) {
            asAdd(s, L" IS NULL");
        } else {
            asAdd(s, L" = ");
            adoStrAddSqlValue(s, &rs->cols[c], row->orig[c]);
        }
        any = 1;
    }
    if (!any) asAdd(s, L"1=1");
}

static int adoRsPersistUpdate(AdoRecordset* rs, AdoRow* row) {
    AdoConnection* c = adoConnOf(rs ? rs->conn : NULL);
    if (!rs || !row || !c || c->state != 1 || !rs->table || !rs->table[0]) return 1; // offline no-op

    if (row->isNew && !row->inserted) {
        AdoStr sql; asInit(&sql);
        asAdd(&sql, L"INSERT INTO ");
        adoStrAddSqlIdent(&sql, rs->table);
        asAdd(&sql, L" (");
        int ncol = 0;
        for (int i = 0; i < rs->colCount; i++) {
            if (!rs->cols[i].name || !row->cells[i]) continue;
            if (ncol++) asAdd(&sql, L", ");
            adoStrAddSqlIdent(&sql, rs->cols[i].name);
        }
        if (ncol == 0) {
            // at least one column with NULL so Access creates a default row
            if (rs->colCount <= 0) { asFree(&sql); return 1; }
            ncol = 1;
            asAdd(&sql, L"");
            asFree(&sql);
            asInit(&sql);
            asAdd(&sql, L"INSERT INTO ");
            adoStrAddSqlIdent(&sql, rs->table);
            asAdd(&sql, L" (");
            adoStrAddSqlIdent(&sql, rs->cols[0].name);
            asAdd(&sql, L") VALUES (NULL)");
        } else {
            asAdd(&sql, L") VALUES (");
            int k = 0;
            for (int i = 0; i < rs->colCount; i++) {
                if (!rs->cols[i].name || !row->cells[i]) continue;
                if (k++) asAdd(&sql, L", ");
                adoStrAddSqlValue(&sql, &rs->cols[i], row->cells[i]);
            }
            asAdd(&sql, L")");
        }
        int ok = adoConnExecSql(c, sql.p ? sql.p : L"", NULL);
        if (adoTrace()) fwprintf(stderr, L"[ADO] insert %ls -> %d\n", sql.p ? sql.p : L"", ok);
        asFree(&sql);
        if (!ok) return 0;
        row->isNew = 0;
        row->inserted = 1;
        adoRsCopyOrigFromCells(rs, row);
        return 1;
    }

    AdoStr sql; asInit(&sql);
    asAdd(&sql, L"UPDATE ");
    adoStrAddSqlIdent(&sql, rs->table);
    asAdd(&sql, L" SET ");
    int nset = 0;
    for (int i = 0; i < rs->colCount; i++) {
        if (!rs->cols[i].name) continue;
        const wchar_t* cur = row->cells[i];
        const wchar_t* old = row->orig ? row->orig[i] : NULL;
        int changed = (cur == NULL && old != NULL) || (cur != NULL && old == NULL) ||
                      (cur && old && wcscmp(cur, old) != 0);
        if (!changed) continue;
        if (nset++) asAdd(&sql, L", ");
        adoStrAddSqlIdent(&sql, rs->cols[i].name);
        asAdd(&sql, L" = ");
        adoStrAddSqlValue(&sql, &rs->cols[i], cur);
    }
    if (nset == 0) { asFree(&sql); return 1; }
    asAdd(&sql, L" WHERE ");
    adoRsAddWhereOrig(&sql, rs, row);
    int ok = adoConnExecSql(c, sql.p ? sql.p : L"", NULL);
    if (adoTrace()) fwprintf(stderr, L"[ADO] update %ls -> %d\n", sql.p ? sql.p : L"", ok);
    asFree(&sql);
    if (!ok) return 0;
    adoRsCopyOrigFromCells(rs, row);
    return 1;
}

static int adoRsPersistDelete(AdoRecordset* rs, AdoRow* row) {
    AdoConnection* c = adoConnOf(rs ? rs->conn : NULL);
    if (!rs || !row || !c || c->state != 1 || !rs->table || !rs->table[0]) return 1;
    if (row->isNew && !row->inserted) return 1;
    AdoStr sql; asInit(&sql);
    asAdd(&sql, L"DELETE FROM ");
    adoStrAddSqlIdent(&sql, rs->table);
    asAdd(&sql, L" WHERE ");
    adoRsAddWhereOrig(&sql, rs, row);
    int ok = adoConnExecSql(c, sql.p ? sql.p : L"", NULL);
    if (adoTrace()) fwprintf(stderr, L"[ADO] delete %ls -> %d\n", sql.p ? sql.p : L"", ok);
    asFree(&sql);
    return ok;
}

// ---------------------------------------------------------------------------
// Name tables
// ---------------------------------------------------------------------------
static const wchar_t* const kConnNames[] = {
    L"Open", L"Close", L"Execute", L"BeginTrans", L"CommitTrans", L"RollbackTrans",
    L"ConnectionString", L"Provider", L"State", L"CursorLocation", L"Mode",
    L"CommandTimeout", L"ConnectionTimeout", L"DefaultDatabase", L"Version",
    L"Errors", L"Properties", L"Attributes"
};
static const wchar_t* const kRsNames[] = {
    L"Open", L"Close", L"AddNew", L"Update", L"UpdateBatch", L"CancelUpdate", L"Cancel",
    L"Delete", L"MoveFirst", L"MoveLast", L"MoveNext", L"MovePrevious", L"Move",
    L"Requery", L"Resync", L"Clone", L"Find", L"Seek", L"GetString", L"NextRecordset",
    L"Supports", L"Fields", L"BOF", L"EOF", L"RecordCount", L"AbsolutePosition",
    L"PercentPosition", L"Bookmark", L"EditMode", L"State", L"CursorType", L"LockType",
    L"CursorLocation", L"ActiveConnection", L"Source", L"Filter", L"Sort", L"MaxRecords",
    L"PageCount", L"PageSize", L"AbsolutePage", L"Status", L"Properties", L"Name", L"Index"
};
static const wchar_t* const kFieldsNames[] = {
    L"Count", L"Item", L"Append", L"Delete", L"Refresh"
};
static const wchar_t* const kFieldNames[] = {
    L"Name", L"Value", L"Type", L"DefinedSize", L"ActualSize", L"Attributes",
    L"NumericScale", L"Precision", L"OriginalValue", L"UnderlyingValue", L"Status",
    L"Properties", L"AppendChunk", L"GetChunk"
};
static const wchar_t* const kCmdNames[] = {
    L"ActiveConnection", L"CommandText", L"CommandType", L"CommandTimeout",
    L"Parameters", L"Execute", L"CreateParameter", L"Prepared", L"Name",
    L"State", L"Cancel", L"Properties"
};
static const wchar_t* const kParamsNames[] = {
    L"Count", L"Item", L"Append", L"Delete", L"Refresh"
};
static const wchar_t* const kParamNames[] = {
    L"Name", L"Value", L"Type", L"Direction", L"Size", L"Precision",
    L"NumericScale", L"Attributes", L"Properties"
};
static const wchar_t* const kErrorsNames[] = {
    L"Count", L"Item", L"Clear", L"Refresh"
};
static const wchar_t* const kErrorNames[] = {
    L"Number", L"Description", L"Source", L"SQLState", L"NativeError",
    L"HelpContext", L"HelpFile", L"Properties"
};
static const wchar_t* const kPropsNames[] = {
    L"Count", L"Item", L"Refresh"
};
static const wchar_t* const kPropNames[] = {
    L"Name", L"Value", L"Type", L"Attributes"
};
static const wchar_t* const kStreamNames[] = {
    L"Open", L"Close", L"LoadFromFile", L"SaveToFile", L"Read", L"ReadText",
    L"Write", L"WriteText", L"CopyTo", L"Flush", L"SetEOS", L"Cancel",
    L"Type", L"Charset", L"Size", L"Position", L"EOS", L"Mode", L"State", L"LineSeparator"
};

#define ADO_ARRAY_COUNT(a) ((int)(sizeof(a) / sizeof((a)[0])))

static int adoLookupName(const wchar_t* const* tbl, int n, const wchar_t* name) {
    if (!name) return 0;
    for (int i = 0; i < n; i++) {
        if (tbl[i] && _wcsicmp(tbl[i], name) == 0) return i + 1;
    }
    return 0;
}

static const wchar_t* const* adoNameTableOf(int kind, int* outN) {
    switch (kind) {
        case ADO_K_CONN:    *outN = ADO_ARRAY_COUNT(kConnNames); return kConnNames;
        case ADO_K_RS:
        case ADO_K_RECORD:  *outN = ADO_ARRAY_COUNT(kRsNames); return kRsNames;
        case ADO_K_FIELDS:  *outN = ADO_ARRAY_COUNT(kFieldsNames); return kFieldsNames;
        case ADO_K_FIELD:   *outN = ADO_ARRAY_COUNT(kFieldNames); return kFieldNames;
        case ADO_K_COMMAND: *outN = ADO_ARRAY_COUNT(kCmdNames); return kCmdNames;
        case ADO_K_PARAMS:  *outN = ADO_ARRAY_COUNT(kParamsNames); return kParamsNames;
        case ADO_K_PARAM:   *outN = ADO_ARRAY_COUNT(kParamNames); return kParamNames;
        case ADO_K_ERRORS:  *outN = ADO_ARRAY_COUNT(kErrorsNames); return kErrorsNames;
        case ADO_K_ERROR:   *outN = ADO_ARRAY_COUNT(kErrorNames); return kErrorNames;
        case ADO_K_PROPS:   *outN = ADO_ARRAY_COUNT(kPropsNames); return kPropsNames;
        case ADO_K_PROP:    *outN = ADO_ARRAY_COUNT(kPropNames); return kPropNames;
        case ADO_K_STREAM:  *outN = ADO_ARRAY_COUNT(kStreamNames); return kStreamNames;
        default: *outN = 0; return NULL;
    }
}

// enum member indices (1-based, same order as tables above)
enum {
    C_OPEN = 1, C_CLOSE, C_EXECUTE, C_BEGINTRANS, C_COMMITTRANS, C_ROLLBACKTRANS,
    C_CONNECTIONSTRING, C_PROVIDER, C_STATE, C_CURSORLOCATION, C_MODE,
    C_COMMANDTIMEOUT, C_CONNECTIONTIMEOUT, C_DEFAULTDATABASE, C_VERSION,
    C_ERRORS, C_PROPERTIES, C_ATTRIBUTES
};
enum {
    R_OPEN = 1, R_CLOSE, R_ADDNEW, R_UPDATE, R_UPDATEBATCH, R_CANCELUPDATE, R_CANCEL,
    R_DELETE, R_MOVEFIRST, R_MOVELAST, R_MOVENEXT, R_MOVEPREVIOUS, R_MOVE,
    R_REQUERY, R_RESYNC, R_CLONE, R_FIND, R_SEEK, R_GETSTRING, R_NEXTRECORDSET,
    R_SUPPORTS, R_FIELDS, R_BOF, R_EOF, R_RECORDCOUNT, R_ABSOLUTEPOSITION,
    R_PERCENTPOSITION, R_BOOKMARK, R_EDITMODE, R_STATE, R_CURSORTYPE, R_LOCKTYPE,
    R_CURSORLOCATION, R_ACTIVECONNECTION, R_SOURCE, R_FILTER, R_SORT, R_MAXRECORDS,
    R_PAGECOUNT, R_PAGESIZE, R_ABSOLUTEPAGE, R_STATUS, R_PROPERTIES, R_NAME, R_INDEX
};
enum { FLDS_COUNT = 1, FLDS_ITEM, FLDS_APPEND, FLDS_DELETE, FLDS_REFRESH };
enum {
    FLD_NAME = 1, FLD_VALUE, FLD_TYPE, FLD_DEFINEDSIZE, FLD_ACTUALSIZE, FLD_ATTRIBUTES,
    FLD_NUMERICSCALE, FLD_PRECISION, FLD_ORIGINALVALUE, FLD_UNDERLYINGVALUE, FLD_STATUS,
    FLD_PROPERTIES, FLD_APPENDCHUNK, FLD_GETCHUNK
};
enum {
    CMD_ACTIVECONNECTION = 1, CMD_COMMANDTEXT, CMD_COMMANDTYPE, CMD_COMMANDTIMEOUT,
    CMD_PARAMETERS, CMD_EXECUTE, CMD_CREATEPARAMETER, CMD_PREPARED, CMD_NAME,
    CMD_STATE, CMD_CANCEL, CMD_PROPERTIES
};
enum { PS_COUNT = 1, PS_ITEM, PS_APPEND, PS_DELETE, PS_REFRESH };
enum {
    P_NAME = 1, P_VALUE, P_TYPE, P_DIRECTION, P_SIZE, P_PRECISION, P_NUMERICSCALE,
    P_ATTRIBUTES, P_PROPERTIES
};
enum { ERRS_COUNT = 1, ERRS_ITEM, ERRS_CLEAR, ERRS_REFRESH };
enum {
    ERR_NUMBER = 1, ERR_DESCRIPTION, ERR_SOURCE, ERR_SQLSTATE, ERR_NATIVEERROR,
    ERR_HELPCONTEXT, ERR_HELPFILE, ERR_PROPERTIES
};
enum { PRS_COUNT = 1, PRS_ITEM, PRS_REFRESH };
enum { PR_NAME = 1, PR_VALUE, PR_TYPE, PR_ATTRIBUTES };
enum {
    ST_OPEN = 1, ST_CLOSE, ST_LOADFROMFILE, ST_SAVETOFILE, ST_READ, ST_READTEXT,
    ST_WRITE, ST_WRITETEXT, ST_COPYTO, ST_FLUSH, ST_SETEOS, ST_CANCEL,
    ST_TYPE, ST_CHARSET, ST_SIZE, ST_POSITION, ST_EOS, ST_MODE, ST_STATE, ST_LINESEPARATOR
};

// ---------------------------------------------------------------------------
// Little collection helpers (Properties / Errors)
// ---------------------------------------------------------------------------
static AdoObj* adoGetEmptyPropsCache(AdoObj** cache, AdoObj* owner) {
    if (!*cache) {
        AdoObj* p = adoNewObj(ADO_K_PROPS, 1);
        if (!p) return NULL;
        p->owner = owner;
        *cache = p;
        vb6_ComRememberProgID(p, L"ADODB.Properties");
    }
    return *cache;
}

static void adoConnPushError(AdoConnection* c, long number, const wchar_t* desc, const wchar_t* source) {
    if (!c) return;
    if (c->errCount >= c->errCap) {
        int nc = c->errCap ? c->errCap * 2 : 4;
        AdoErrorInfo* p = (AdoErrorInfo*)realloc(c->errors, (size_t)nc * sizeof(AdoErrorInfo));
        if (!p) return;
        c->errors = p; c->errCap = nc;
    }
    AdoErrorInfo* e = &c->errors[c->errCount++];
    memset(e, 0, sizeof(*e));
    e->number = number;
    if (desc) wcsncpy(e->desc, desc, 511);
    if (source) wcsncpy(e->source, source, 255);
}

static AdoObj* adoGetErrorsCache(AdoConnection* c) {
    if (!c) return NULL;
    if (!c->errorsCache) {
        AdoObj* e = adoNewObj(ADO_K_ERRORS, 1);
        if (!e) return NULL;
        e->owner = (AdoObj*)c;
        c->errorsCache = e;
        vb6_ComRememberProgID(e, L"ADODB.Errors");
    }
    return c->errorsCache;
}

// ---------------------------------------------------------------------------
// Parameter helpers
// ---------------------------------------------------------------------------
static AdoObj* adoGetParamsCache(AdoCommand* cmd) {
    if (!cmd) return NULL;
    if (!cmd->paramsCache) {
        AdoObj* p = adoNewObj(ADO_K_PARAMS, 1);
        if (!p) return NULL;
        p->owner = (AdoObj*)cmd;
        cmd->paramsCache = p;
        vb6_ComRememberProgID(p, L"ADODB.Parameters");
    }
    return cmd->paramsCache;
}

static int adoParamsEnsureObjCache(AdoCommand* cmd, int need) {
    if (need <= cmd->paramObjCap) return 1;
    int nc = cmd->paramObjCap ? cmd->paramObjCap * 2 : 8;
    while (nc < need) nc *= 2;
    AdoObj** p = (AdoObj**)realloc(cmd->paramObjs, (size_t)nc * sizeof(AdoObj*));
    if (!p) return 0;
    memset(p + cmd->paramObjCap, 0, (size_t)(nc - cmd->paramObjCap) * sizeof(AdoObj*));
    cmd->paramObjs = p; cmd->paramObjCap = nc;
    return 1;
}

static AdoParamInfo* adoParamsAdd(AdoCommand* cmd, const wchar_t* name, int type, int direction,
                                  long size, int precision, int numericScale, const wchar_t* value) {
    if (!cmd) return NULL;
    if (cmd->paramCount >= cmd->paramCap) {
        int nc = cmd->paramCap ? cmd->paramCap * 2 : 8;
        AdoParamInfo* p = (AdoParamInfo*)realloc(cmd->params, (size_t)nc * sizeof(AdoParamInfo));
        if (!p) return NULL;
        memset(p + cmd->paramCap, 0, (size_t)(nc - cmd->paramCap) * sizeof(AdoParamInfo));
        cmd->params = p; cmd->paramCap = nc;
    }
    AdoParamInfo* pi = &cmd->params[cmd->paramCount++];
    memset(pi, 0, sizeof(*pi));
    if (name) wcsncpy(pi->name, name, 127);
    pi->type = type ? type : 202;
    pi->direction = direction ? direction : 1;
    pi->size = size;
    pi->precision = precision;
    pi->numericScale = numericScale;
    pi->value = adoDup(value);
    return pi;
}

static AdoObj* adoParamsGetObj(AdoCommand* cmd, int idx) {
    if (!cmd || idx < 0 || idx >= cmd->paramCount) return NULL;
    if (!adoParamsEnsureObjCache(cmd, cmd->paramCount)) return NULL;
    if (!cmd->paramObjs[idx]) {
        AdoObj* p = adoNewObj(ADO_K_PARAM, 1);
        if (!p) return NULL;
        p->owner = (AdoObj*)cmd;
        p->index = idx;
        cmd->paramObjs[idx] = p;
        vb6_ComRememberProgID(p, L"ADODB.Parameter");
    }
    return cmd->paramObjs[idx];
}

static wchar_t* adoSubstituteParams(AdoCommand* cmd, const wchar_t* sql) {
    if (!cmd || !sql) return adoDup(sql ? sql : L"");
    AdoStr out; asInit(&out);
    int pi = 0;
    int inq = 0;
    for (const wchar_t* p = sql; *p; p++) {
        if (*p == L'\'') inq = !inq;
        if (*p == L'?' && !inq && pi < cmd->paramCount) {
            adoStrAddSqlLiteral(&out, cmd->params[pi].value);
            pi++;
        } else {
            asAddChar(&out, *p);
        }
    }
    wchar_t* r = out.len ? adoDup(out.p) : adoDup(L"");
    asFree(&out);
    return r;
}

// ---------------------------------------------------------------------------
// Stream helpers
// ---------------------------------------------------------------------------
static int adoStreamReserve(AdoStream* s, size_t extra) {
    size_t need = s->size + extra;
    if (need <= s->cap) return 1;
    size_t nc = s->cap ? s->cap * 2 : 256;
    while (nc < need) nc *= 2;
    unsigned char* p = (unsigned char*)realloc(s->data, nc);
    if (!p) return 0;
    s->data = p; s->cap = nc;
    return 1;
}

static int adoStreamAppendBytes(AdoStream* s, const unsigned char* b, size_t n) {
    if (!s) return 0;
    if (s->pos > s->size) s->pos = s->size;
    if (!adoStreamReserve(s, (s->pos - s->size) + n + 1)) {
        // reserve() grows by size+extra; pos<=size so size+extra covers pos+n
        if (!adoStreamReserve(s, n + (s->pos > 0 ? 0 : 0))) return 0;
    }
    if (n) {
        if (s->pos + n > s->cap) return 0;
        memcpy(s->data + s->pos, b, n);
        s->pos += n;
        if (s->pos > s->size) s->size = s->pos;
    }
    s->eos = (s->pos >= s->size);
    return 1;
}

static unsigned char* adoTextEncode(const wchar_t* text, int charset, size_t* outLen) {
    *outLen = 0;
    if (!text) return (unsigned char*)calloc(1, 1);
    size_t n = wcslen(text);
    if (charset == 1200) {
        size_t bytes = n * sizeof(wchar_t);
        unsigned char* p = (unsigned char*)malloc(bytes ? bytes : 1);
        if (p) memcpy(p, text, bytes);
        *outLen = bytes;
        return p;
    }
    UINT cp = (charset == 65001) ? CP_UTF8 : (charset == 936 ? 936 : (UINT)charset);
    if (cp == 0) cp = CP_UTF8;
    int need = WideCharToMultiByte(cp, 0, text, (int)n, NULL, 0, NULL, NULL);
    if (need <= 0) return (unsigned char*)calloc(1, 1);
    unsigned char* p = (unsigned char*)malloc((size_t)need);
    if (!p) return NULL;
    WideCharToMultiByte(cp, 0, text, (int)n, (char*)p, need, NULL, NULL);
    *outLen = (size_t)need;
    return p;
}

static wchar_t* adoTextDecode(const unsigned char* data, size_t len, int charset, size_t* consumedChars) {
    if (consumedChars) *consumedChars = 0;
    if (!data || len == 0) return adoDup(L"");
    if (charset == 1200) {
        size_t wc = len / sizeof(wchar_t);
        wchar_t* p = (wchar_t*)malloc((wc + 1) * sizeof(wchar_t));
        if (!p) return NULL;
        memcpy(p, data, wc * sizeof(wchar_t));
        p[wc] = 0;
        if (consumedChars) *consumedChars = wc;
        return p;
    }
    UINT cp = (charset == 65001) ? CP_UTF8 : (charset == 936 ? 936 : (UINT)charset);
    if (cp == 0) cp = CP_UTF8;
    int need = MultiByteToWideChar(cp, 0, (const char*)data, (int)len, NULL, 0);
    if (need <= 0) return adoDup(L"");
    wchar_t* p = (wchar_t*)malloc((size_t)(need + 1) * sizeof(wchar_t));
    if (!p) return NULL;
    MultiByteToWideChar(cp, 0, (const char*)data, (int)len, p, need);
    p[need] = 0;
    if (consumedChars) *consumedChars = (size_t)need;
    return p;
}

// ---------------------------------------------------------------------------
// Invoke implementations
// ---------------------------------------------------------------------------
static HRESULT adoInvokeConn(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result);
static HRESULT adoInvokeRs(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result);
static HRESULT adoInvokeFields(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result);
static HRESULT adoInvokeField(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result);
static HRESULT adoInvokeCommand(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result);
static HRESULT adoInvokeParams(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result);
static HRESULT adoInvokeParam(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result);
static HRESULT adoInvokeErrors(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result);
static HRESULT adoInvokeError(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result);
static HRESULT adoInvokeProps(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result);
static HRESULT adoInvokeProp(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result);
static HRESULT adoInvokeStream(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result);

static HRESULT adoInvokeConnection(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    AdoConnection* c = (AdoConnection*)o;
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) {
        VARIANT* v = adoPutValue(dp);
        switch (dispid) {
            case C_CONNECTIONSTRING: {
                wchar_t* owned = NULL;
                const wchar_t* s = adoArgStrCached(v, &owned);
                if (s) { wcsncpy(c->connStr, s, 2047); c->connStr[2047] = 0; }
                if (owned) free(owned);
                break;
            }
            case C_PROVIDER: {
                wchar_t* owned = NULL;
                const wchar_t* s = adoArgStrCached(v, &owned);
                if (s) { wcsncpy(c->provider, s, 127); c->provider[127] = 0; }
                if (owned) free(owned);
                break;
            }
            case C_CURSORLOCATION: c->cursorLocation = (int)adoArgLong(v, c->cursorLocation); break;
            case C_MODE: c->mode = (int)adoArgLong(v, c->mode); break;
            case C_COMMANDTIMEOUT: c->commandTimeout = (int)adoArgLong(v, c->commandTimeout); break;
            case C_CONNECTIONTIMEOUT: c->connectionTimeout = (int)adoArgLong(v, c->connectionTimeout); break;
            case C_DEFAULTDATABASE:
            case C_ATTRIBUTES: break;
            default: break;
        }
        return S_OK;
    }
    switch (dispid) {
        case C_OPEN: {
            VARIANT* a0 = adoArgAt(dp, 0);
            VARIANT* a1 = adoArgAt(dp, 1);
            VARIANT* a2 = adoArgAt(dp, 2);
            wchar_t* o0 = NULL; wchar_t* o1 = NULL; wchar_t* o2 = NULL;
            const wchar_t* s0 = NULL;
            if (a0 && a0->vt == VT_BSTR && a0->bstrVal) s0 = a0->bstrVal;
            else if (a0 && !adoArgIsMissing(a0)) { o0 = adoVariantToNewStr(a0); s0 = o0; }
            const wchar_t* user = adoArgStrCached(a1, &o1);
            const wchar_t* pass = adoArgStrCached(a2, &o2);
            AdoStr cs; asInit(&cs);
            asAdd(&cs, (s0 && *s0) ? s0 : c->connStr);
            if (user && *user && !wcsstr(cs.p, L"User ID") && !wcsstr(cs.p, L"UID=")) {
                if (cs.len && cs.p[cs.len - 1] != L';') asAddChar(&cs, L';');
                asAddFmt(&cs, L"User ID=%ls;", user);
            }
            if (pass && *pass && !wcsstr(cs.p, L"Password") && !wcsstr(cs.p, L"PWD=")) {
                if (cs.len && cs.p[cs.len - 1] != L';') asAddChar(&cs, L';');
                asAddFmt(&cs, L"Password=%ls;", pass);
            }
            int ok = adoConnOpenString(c, cs.p ? cs.p : L"");
            if (!ok) adoConnPushError(c, 3704, L"Provider cannot be found or connection failed", L"ADODB.Connection");
            if (o0) free(o0); if (o1) free(o1); if (o2) free(o2);
            asFree(&cs);
            return ok ? S_OK : E_FAIL;
        }
        case C_CLOSE: {
            if (c->hDbc) {
                A_SQLDisconnect(c->hDbc);
                A_SQLFreeHandle(SQL_HANDLE_DBC, c->hDbc);
                c->hDbc = NULL;
            }
            if (c->hEnv) { A_SQLFreeHandle(SQL_HANDLE_ENV, c->hEnv); c->hEnv = NULL; }
            c->state = 0;
            return S_OK;
        }
        case C_EXECUTE: {
            VARIANT* a0 = adoArgAt(dp, 0);
            wchar_t* owned = NULL;
            const wchar_t* sql = adoArgStrCached(a0, &owned);
            if (!sql || !*sql) { if (owned) free(owned); adoSetEmpty(result); return S_OK; }
            if (c->state != 1) {
                if (!c->connStr[0] || !adoConnOpenString(c, c->connStr)) {
                    if (owned) free(owned); adoSetEmpty(result); return E_FAIL;
                }
            }
            AdoRecordset* rs = (AdoRecordset*)adoNewObj(ADO_K_RS, 0);
            if (!rs) { if (owned) free(owned); return E_OUTOFMEMORY; }
            adoAddRef((AdoObj*)c);
            rs->conn = (AdoObj*)c;
            rs->cursorType = 0;
            rs->lockType = 1;
            adoRsSetSource(rs, sql);
            int ok = adoConnQuery(c, sql, rs);
            if (!ok) {
                // non-rowset statement fallback (DELETE/UPDATE/INSERT)
                long affected = 0;
                ok = adoConnExecSql(c, sql, &affected);
                rs->state = 0;
            } else if (rs->colCount == 0) {
                rs->state = 0;   // action query returns a closed Recordset like ADO
            }
            if (!ok) {
                if (owned) free(owned);
                adoRelease((AdoObj*)rs);
                adoSetEmpty(result);
                return E_FAIL;
            }
            vb6_ComRememberProgID(rs, L"ADODB.Recordset");
            if (owned) free(owned);
            adoSetOwnedObjResult(result, (AdoObj*)rs);
            return S_OK;
        }
        case C_BEGINTRANS: adoSetInt(result, 0); return S_OK;
        case C_COMMITTRANS:
        case C_ROLLBACKTRANS: adoSetInt(result, 0); return S_OK;
        case C_CONNECTIONSTRING: adoSetBstr(result, c->connStr); return S_OK;
        case C_PROVIDER: adoSetBstr(result, c->provider); return S_OK;
        case C_STATE: adoSetInt(result, c->state ? 1 : 0); return S_OK;
        case C_CURSORLOCATION: adoSetInt(result, c->cursorLocation ? c->cursorLocation : 2); return S_OK;
        case C_MODE: adoSetInt(result, c->mode); return S_OK;
        case C_COMMANDTIMEOUT: adoSetInt(result, c->commandTimeout); return S_OK;
        case C_CONNECTIONTIMEOUT: adoSetInt(result, c->connectionTimeout); return S_OK;
        case C_DEFAULTDATABASE: adoSetBstr(result, L""); return S_OK;
        case C_VERSION: adoSetBstr(result, L"6.0"); return S_OK;
        case C_ERRORS:
            adoSetObjResult(result, adoGetErrorsCache(c));
            return S_OK;
        case C_PROPERTIES:
            adoSetObjResult(result, adoGetEmptyPropsCache(&c->propsCache, (AdoObj*)c));
            return S_OK;
        case C_ATTRIBUTES: adoSetInt(result, 0); return S_OK;
        default: break;
    }
    return DISP_E_MEMBERNOTFOUND;
}

static int adoRsMoveTo(AdoRecordset* rs, int row) {
    if (!rs) return 0;
    if (rs->rowCount == 0) { rs->curRow = 0; return 1; }
    if (row < -1) row = -1;
    if (row > rs->rowCount) row = rs->rowCount;
    rs->curRow = row;
    return 1;
}

static HRESULT adoInvokeRecordset(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    AdoRecordset* rs = (AdoRecordset*)o;
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;

    if (isPut) {
        VARIANT* v = adoPutValue(dp);
        if (dispid == DISPID_VALUE) {
            int idx = adoArgToFieldIndex(rs, adoPutArg(dp, 0));
            if (idx >= 0) adoRsSetCellVariant(rs, idx, v);
            return S_OK;
        }
        switch (dispid) {
            case R_FIELDS: {
                VARIANT* idxv = adoPutArg(dp, 0);
                int idx = adoArgToFieldIndex(rs, idxv);
                if (idx >= 0) adoRsSetCellVariant(rs, idx, v);
                return S_OK;
            }
            case R_ABSOLUTEPOSITION: {
                long pos = adoArgLong(v, 0);
                if (pos == -2) adoRsMoveTo(rs, -1);
                else if (pos == -3) adoRsMoveTo(rs, rs->rowCount);
                else {
                    long row = pos - 1;
                    if (row < 0) row = 0;
                    if (row >= rs->rowCount) row = rs->rowCount ? rs->rowCount - 1 : 0;
                    adoRsMoveTo(rs, (int)row);
                }
                return S_OK;
            }
            case R_PERCENTPOSITION: {
                double pct = adoArgDouble(v, 0);
                if (rs->rowCount > 0) {
                    int row = (int)((pct / 100.0) * (rs->rowCount - 1) + 0.5);
                    adoRsMoveTo(rs, row);
                }
                return S_OK;
            }
            case R_BOOKMARK: {
                double bm = adoArgDouble(v, 0);
                if (bm >= 1) {
                    int row = (int)bm - 1;
                    if (row < 0) row = 0;
                    if (row >= rs->rowCount) row = rs->rowCount ? rs->rowCount - 1 : 0;
                    adoRsMoveTo(rs, row);
                } else if (bm == 0) {
                    adoRsMoveTo(rs, rs->rowCount ? 0 : 0);
                }
                return S_OK;
            }
            case R_ACTIVECONNECTION: {
                AdoObj* cn = NULL;
                if (v && v->vt == VT_DISPATCH && v->pdispVal && v->pdispVal->lpVtbl == &g_adoVtbl)
                    cn = (AdoObj*)v->pdispVal;
                if (rs->conn) adoRelease(rs->conn);
                rs->conn = cn;
                if (cn) adoAddRef(cn);
                return S_OK;
            }
            case R_SOURCE: {
                wchar_t* owned = NULL;
                const wchar_t* s = adoArgStrCached(v, &owned);
                adoRsSetSource(rs, s ? s : L"");
                if (owned) free(owned);
                return S_OK;
            }
            case R_FILTER: {
                wchar_t* owned = NULL;
                const wchar_t* s = adoArgStrCached(v, &owned);
                adoFreeStr(&rs->filter);
                rs->filter = adoDup(s ? s : L"");
                if (owned) free(owned);
                return S_OK;
            }
            case R_SORT: {
                wchar_t* owned = NULL;
                const wchar_t* s = adoArgStrCached(v, &owned);
                adoFreeStr(&rs->sort);
                rs->sort = adoDup(s ? s : L"");
                if (owned) free(owned);
                return S_OK;
            }
            case R_CURSORTYPE: if (!adoArgIsMissing(v)) rs->cursorType = (int)adoArgLong(v, rs->cursorType); return S_OK;
            case R_LOCKTYPE: if (!adoArgIsMissing(v)) rs->lockType = (int)adoArgLong(v, rs->lockType); return S_OK;
            case R_CURSORLOCATION: if (!adoArgIsMissing(v)) rs->cursorLocation = (int)adoArgLong(v, rs->cursorLocation); return S_OK;
            case R_MAXRECORDS: if (!adoArgIsMissing(v)) rs->maxRecords = (int)adoArgLong(v, rs->maxRecords); return S_OK;
            case R_PAGESIZE: if (!adoArgIsMissing(v)) rs->pageSize = (int)adoArgLong(v, rs->pageSize); return S_OK;
            case R_ABSOLUTEPAGE: if (!adoArgIsMissing(v)) rs->absPage = (int)adoArgLong(v, rs->absPage); return S_OK;
            default: break;
        }
        adoSetEmpty(result);
        return S_OK;
    }

    // Default member `rs(i)` / `rs("field")`: treat as field value read (common ADO shorthand).
    if (dispid == DISPID_VALUE) {
        int idx = -1;
        if (dp && dp->cArgs >= 1) idx = adoArgToFieldIndex(rs, adoArgAt(dp, 0));
        if (idx < 0) { adoSetEmpty(result); return S_OK; }
        if (!rs->rows || rs->curRow < 0 || rs->curRow >= rs->rowCount) { adoSetNull(result); return S_OK; }
        const wchar_t* cell = rs->rows[rs->curRow].cells[idx];
        if (!cell) adoSetNull(result); else adoSetBstr(result, cell);
        return S_OK;
    }

    switch (dispid) {
        case R_OPEN: {
            VARIANT* a0 = adoArgAt(dp, 0);
            VARIANT* a1 = adoArgAt(dp, 1);
            VARIANT* a2 = adoArgAt(dp, 2);
            VARIANT* a3 = adoArgAt(dp, 3);
            if (dp && dp->cArgs > 0 && !adoArgIsMissing(a0)) {
                wchar_t* ownedSrc = NULL;
                const wchar_t* src = adoArgStrCached(a0, &ownedSrc);
                AdoConnection* cn = NULL;
                AdoObj* cnObj = NULL;
                int cnAddRef = 0;
                const wchar_t* connStr = NULL;
                wchar_t* ownedConn = NULL;
                if (a1 && !adoArgIsMissing(a1)) {
                    if ((a1->vt == VT_DISPATCH || a1->vt == VT_UNKNOWN) && a1->pdispVal) {
                        void* p = (void*)a1->pdispVal;
                        if (((AdoObj*)p)->lpVtbl == &g_adoVtbl && adoConnOf((AdoObj*)p)) {
                            cn = (AdoConnection*)p;
                            cnObj = (AdoObj*)p;
                        }
                    } else {
                        connStr = adoArgStrCached(a1, &ownedConn);
                    }
                }
                if (!cn && rs->conn && adoConnOf(rs->conn)) cn = (AdoConnection*)rs->conn;
                if (!cn && connStr && *connStr) {
                    cn = (AdoConnection*)adoNewObj(ADO_K_CONN, 0);
                    if (cn) {
                        vb6_ComRememberProgID(cn, L"ADODB.Connection");
                        adoConnOpenString(cn, connStr);
                        cnObj = (AdoObj*)cn;
                        cnAddRef = 2; // creator + assign transfer
                    }
                }
                if (!cn) {
                    // No connection: if fields already exist, open as offline recordset.
                    rs->state = 1;
                    rs->cursorType = (int)adoArgLong(a2, rs->cursorType);
                    rs->lockType = (int)adoArgLong(a3, rs->lockType);
                    if (ownedSrc) free(ownedSrc);
                    if (ownedConn) free(ownedConn);
                    adoSetEmpty(result);
                    return S_OK;
                }
                if (cn->state != 1 && !adoConnOpenString(cn, cn->connStr)) {
                    if (ownedSrc) free(ownedSrc);
                    if (ownedConn) free(ownedConn);
                    if (cnAddRef == 2) adoRelease(cnObj);
                    adoSetEmpty(result);
                    return E_FAIL;
                }
                adoRsSetSource(rs, src ? src : L"");
                int ok = adoConnQuery(cn, src ? src : L"", rs);
                if (!ok) {
                    // maybe source is a table name rather than full SQL
                    AdoStr sql; asInit(&sql);
                    asAdd(&sql, L"SELECT * FROM [");
                    asAdd(&sql, src ? src : L"");
                    asAdd(&sql, L"]");
                    ok = adoConnQuery(cn, sql.p ? sql.p : L"", rs);
                    asFree(&sql);
                }
                if (!ok) {
                    if (ownedSrc) free(ownedSrc);
                    if (ownedConn) free(ownedConn);
                    if (cnAddRef == 2) adoRelease(cnObj);
                    adoSetEmpty(result);
                    return E_FAIL;
                }
                rs->cursorType = (int)adoArgLong(a2, rs->cursorType);
                rs->lockType = (int)adoArgLong(a3, rs->lockType);
                if (rs->conn) adoRelease(rs->conn);
                rs->conn = cnObj;
                if (cnObj) adoAddRef(cnObj);
                if (cnAddRef == 2) adoRelease(cnObj); // release creator ref, rs holds one
                if (ownedSrc) free(ownedSrc);
                if (ownedConn) free(ownedConn);
                adoSetEmpty(result);
                return S_OK;
            }
            // Open with no arguments (offline recordset built via Fields.Append)
            rs->state = 1;
            rs->curRow = 0;
            rs->editMode = 0;
            adoSetEmpty(result);
            return S_OK;
        }
        case R_CLOSE:
            rs->state = 0;
            adoSetEmpty(result);
            return S_OK;
        case R_ADDNEW: {
            if (!rs->state) rs->state = 1;
            int r = adoRsAppendRow(rs, 1);
            if (r < 0) return E_OUTOFMEMORY;
            rs->curRow = r;
            rs->editMode = 2;
            // optional Field/Values array args are ignored; field writes follow
            adoSetEmpty(result);
            return S_OK;
        }
        case R_UPDATE:
        case R_UPDATEBATCH: {
            if (rs->rows && rs->curRow >= 0 && rs->curRow < rs->rowCount) {
                adoRsPersistUpdate(rs, &rs->rows[rs->curRow]);
            }
            rs->editMode = 0;
            adoSetEmpty(result);
            return S_OK;
        }
        case R_CANCELUPDATE: {
            if (rs->rows && rs->curRow >= 0 && rs->curRow < rs->rowCount) {
                AdoRow* row = &rs->rows[rs->curRow];
                if (row->isNew && !row->inserted) {
                    adoRowFree(row, rs->colCount);
                    if (rs->curRow < rs->rowCount - 1)
                        memmove(&rs->rows[rs->curRow], &rs->rows[rs->curRow + 1],
                                (size_t)(rs->rowCount - rs->curRow - 1) * sizeof(AdoRow));
                    rs->rowCount--;
                    if (rs->curRow >= rs->rowCount) rs->curRow = rs->rowCount ? rs->rowCount - 1 : 0;
                } else {
                    for (int c = 0; c < rs->colCount; c++) {
                        adoFreeStr(&row->cells[c]);
                        row->cells[c] = adoDup(row->orig ? row->orig[c] : NULL);
                    }
                }
            }
            rs->editMode = 0;
            adoSetEmpty(result);
            return S_OK;
        }
        case R_CANCEL:
            rs->editMode = 0;
            adoSetEmpty(result);
            return S_OK;
        case R_DELETE: {
            if (rs->rows && rs->curRow >= 0 && rs->curRow < rs->rowCount) {
                AdoRow* row = &rs->rows[rs->curRow];
                adoRsPersistDelete(rs, row);
                adoRowFree(row, rs->colCount);
                if (rs->curRow < rs->rowCount - 1)
                    memmove(&rs->rows[rs->curRow], &rs->rows[rs->curRow + 1],
                            (size_t)(rs->rowCount - rs->curRow - 1) * sizeof(AdoRow));
                rs->rowCount--;
                if (rs->rowCount == 0) rs->curRow = 0;
                else if (rs->curRow >= rs->rowCount) rs->curRow = rs->rowCount; // EOF
            }
            adoSetEmpty(result);
            return S_OK;
        }
        case R_MOVEFIRST:
            adoRsMoveTo(rs, rs->rowCount ? 0 : 0);
            adoSetEmpty(result);
            return S_OK;
        case R_MOVELAST:
            adoRsMoveTo(rs, rs->rowCount ? rs->rowCount - 1 : 0);
            adoSetEmpty(result);
            return S_OK;
        case R_MOVENEXT:
            if (rs->rowCount == 0) adoRsMoveTo(rs, 0);
            else if (rs->curRow < 0) adoRsMoveTo(rs, 0);
            else adoRsMoveTo(rs, rs->curRow + 1);
            adoSetEmpty(result);
            return S_OK;
        case R_MOVEPREVIOUS:
            if (rs->rowCount == 0) adoRsMoveTo(rs, 0);
            else if (rs->curRow >= rs->rowCount) adoRsMoveTo(rs, rs->rowCount - 1);
            else adoRsMoveTo(rs, rs->curRow - 1);
            adoSetEmpty(result);
            return S_OK;
        case R_MOVE: {
            VARIANT* a0 = adoArgAt(dp, 0);
            long n = adoArgLong(a0, 0);
            if (rs->rowCount == 0) adoRsMoveTo(rs, 0);
            else {
                int base = (rs->curRow < 0) ? 0 : (rs->curRow >= rs->rowCount ? rs->rowCount - 1 : rs->curRow);
                adoRsMoveTo(rs, base + (int)n);
            }
            adoSetEmpty(result);
            return S_OK;
        }
        case R_REQUERY: {
            if (rs->conn && rs->source && rs->source[0]) {
                AdoConnection* cn = adoConnOf(rs->conn);
                if (cn && cn->state == 1) adoConnQuery(cn, rs->source, rs);
            } else {
                rs->curRow = 0;
            }
            adoSetEmpty(result);
            return S_OK;
        }
        case R_RESYNC:
            adoSetEmpty(result);
            return S_OK;
        case R_CLONE: {
            AdoRecordset* cp = (AdoRecordset*)adoNewObj(ADO_K_RS, 0);
            if (!cp) return E_OUTOFMEMORY;
            cp->state = rs->state;
            cp->cursorType = rs->cursorType;
            cp->lockType = rs->lockType;
            cp->cursorLocation = rs->cursorLocation;
            adoRsSetSource(cp, rs->source ? rs->source : L"");
            if (rs->conn) { cp->conn = rs->conn; adoAddRef(cp->conn); }
            for (int c = 0; c < rs->colCount; c++) {
                adoRsAddCol(cp, rs->cols[c].name, rs->cols[c].type, rs->cols[c].definedSize, rs->cols[c].attributes);
            }
            for (int r = 0; r < rs->rowCount; r++) {
                int ri = adoRsAppendRow(cp, 0);
                if (ri < 0) break;
                for (int c = 0; c < rs->colCount; c++) {
                    cp->rows[ri].cells[c] = adoDup(rs->rows[r].cells[c]);
                    cp->rows[ri].orig[c] = adoDup(rs->rows[r].orig ? rs->rows[r].orig[c] : rs->rows[r].cells[c]);
                }
            }
            cp->curRow = rs->curRow;
            vb6_ComRememberProgID(cp, L"ADODB.Recordset");
            adoSetOwnedObjResult(result, (AdoObj*)cp);
            return S_OK;
        }
        case R_FIND:
        case R_SEEK:
            adoSetEmpty(result);
            return S_OK;
        case R_GETSTRING: {
            AdoStr out; asInit(&out);
            for (int r = 0; r < rs->rowCount; r++) {
                for (int c = 0; c < rs->colCount; c++) {
                    if (c) asAddChar(&out, L'\t');
                    if (rs->rows[r].cells[c]) asAdd(&out, rs->rows[r].cells[c]);
                }
                asAdd(&out, L"\r\n");
            }
            adoSetBstr(result, out.p ? out.p : L"");
            asFree(&out);
            return S_OK;
        }
        case R_NEXTRECORDSET:
            adoSetEmpty(result);
            return S_OK;
        case R_SUPPORTS:
            adoSetBool(result, 0);
            return S_OK;
        case R_FIELDS: {
            if (dp && dp->cArgs >= 1) {
                int idx = adoArgToFieldIndex(rs, adoArgAt(dp, 0));
                AdoObj* f = adoRsGetFieldObj(rs, idx);
                if (f) adoSetObjResult(result, f);
                else adoSetEmpty(result);
                return S_OK;
            }
            AdoObj* fs = adoRsGetFieldsObj(rs);
            if (fs) adoSetObjResult(result, fs);
            else adoSetEmpty(result);
            return S_OK;
        }
        case R_BOF:
            adoSetBool(result, (rs->rowCount == 0) || (rs->curRow < 0));
            return S_OK;
        case R_EOF:
            adoSetBool(result, (rs->rowCount == 0) || (rs->curRow >= rs->rowCount));
            return S_OK;
        case R_RECORDCOUNT:
            adoSetInt(result, rs->rowCount);
            return S_OK;
        case R_ABSOLUTEPOSITION:
            if (rs->rowCount == 0) adoSetInt(result, -3);
            else if (rs->curRow < 0) adoSetInt(result, -2);
            else if (rs->curRow >= rs->rowCount) adoSetInt(result, -3);
            else adoSetInt(result, rs->curRow + 1);
            return S_OK;
        case R_PERCENTPOSITION:
            if (rs->rowCount > 0 && rs->curRow >= 0 && rs->curRow < rs->rowCount)
                adoSetDouble(result, (double)(rs->curRow + 1) / (double)rs->rowCount * 100.0);
            else adoSetDouble(result, 0.0);
            return S_OK;
        case R_BOOKMARK:
            if (rs->curRow >= 0 && rs->curRow < rs->rowCount) adoSetDouble(result, (double)(rs->curRow + 1));
            else adoSetDouble(result, 0.0);
            return S_OK;
        case R_EDITMODE:
            adoSetInt(result, rs->editMode);
            return S_OK;
        case R_STATE:
            adoSetInt(result, rs->state ? 1 : 0);
            return S_OK;
        case R_CURSORTYPE:
            adoSetInt(result, rs->cursorType);
            return S_OK;
        case R_LOCKTYPE:
            adoSetInt(result, rs->lockType);
            return S_OK;
        case R_CURSORLOCATION:
            adoSetInt(result, rs->cursorLocation ? rs->cursorLocation : 2);
            return S_OK;
        case R_ACTIVECONNECTION:
            if (rs->conn) adoSetObjResult(result, rs->conn); else adoSetEmpty(result);
            return S_OK;
        case R_SOURCE:
            adoSetBstr(result, rs->source ? rs->source : L"");
            return S_OK;
        case R_FILTER:
            adoSetBstr(result, rs->filter ? rs->filter : L"");
            return S_OK;
        case R_SORT:
            adoSetBstr(result, rs->sort ? rs->sort : L"");
            return S_OK;
        case R_MAXRECORDS:
            adoSetInt(result, rs->maxRecords);
            return S_OK;
        case R_PAGECOUNT:
            if (rs->pageSize > 0) adoSetInt(result, (rs->rowCount + rs->pageSize - 1) / rs->pageSize);
            else adoSetInt(result, rs->rowCount ? 1 : 0);
            return S_OK;
        case R_PAGESIZE:
            adoSetInt(result, rs->pageSize);
            return S_OK;
        case R_ABSOLUTEPAGE:
            adoSetInt(result, rs->absPage ? rs->absPage : 1);
            return S_OK;
        case R_STATUS:
            adoSetInt(result, 0);
            return S_OK;
        case R_PROPERTIES:
            adoSetObjResult(result, adoGetEmptyPropsCache(&rs->propsCache, (AdoObj*)rs));
            return S_OK;
        case R_NAME:
            adoSetBstr(result, L"");
            return S_OK;
        case R_INDEX:
            adoSetInt(result, 0);
            return S_OK;
        default: break;
    }
    return DISP_E_MEMBERNOTFOUND;
}

// Fields collection ----------------------------------------------------------
static HRESULT adoInvokeFields(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    AdoRecordset* rs = adoFieldsRs(o);
    if (!rs) return DISP_E_MEMBERNOTFOUND;
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) {
        if (dispid == FLDS_ITEM || dispid == DISPID_VALUE) {
            VARIANT* idxv = adoPutArg(dp, 0);
            int idx = adoArgToFieldIndex(rs, idxv);
            if (idx >= 0) adoRsSetCellVariant(rs, idx, adoPutValue(dp));
        }
        return S_OK;
    }
    if (dispid == DISPID_VALUE || dispid == FLDS_ITEM) {
        int idx = -1;
        if (dp && dp->cArgs >= 1) idx = adoArgToFieldIndex(rs, adoArgAt(dp, 0));
        AdoObj* f = adoRsGetFieldObj(rs, idx);
        if (f) adoSetObjResult(result, f);
        else adoSetEmpty(result);
        return S_OK;
    }
    switch (dispid) {
        case FLDS_COUNT:
            adoSetInt(result, rs->colCount);
            return S_OK;
        case FLDS_APPEND: {
            VARIANT* a0 = adoArgAt(dp, 0);
            VARIANT* a1 = adoArgAt(dp, 1);
            VARIANT* a2 = adoArgAt(dp, 2);
            VARIANT* a3 = adoArgAt(dp, 3);
            wchar_t* owned = NULL;
            const wchar_t* name = adoArgStrCached(a0, &owned);
            if (!name || !*name) {
                if (owned) free(owned);
                AdoStr nm; asInit(&nm); asAddFmt(&nm, L"Field%d", rs->colCount + 1);
                name = nm.p; owned = nm.p;
            }
            int type = (int)adoArgLong(a1, 202);
            long size = adoArgLong(a2, 0);
            long attrs = adoArgLong(a3, 0);
            int idx = adoRsAddCol(rs, name, type, size, attrs);
            if (owned) free(owned);
            if (idx < 0) return E_OUTOFMEMORY;
            // extend existing rows with NULL cell slots
            for (int r = 0; r < rs->rowCount; r++) {
                rs->rows[r].cells = (wchar_t**)realloc(rs->rows[r].cells, (size_t)rs->colCount * sizeof(wchar_t*));
                rs->rows[r].orig = (wchar_t**)realloc(rs->rows[r].orig, (size_t)rs->colCount * sizeof(wchar_t*));
                if (rs->rows[r].cells) rs->rows[r].cells[rs->colCount - 1] = NULL;
                if (rs->rows[r].orig) rs->rows[r].orig[rs->colCount - 1] = NULL;
            }
            adoSetEmpty(result);
            return S_OK;
        }
        case FLDS_DELETE: {
            VARIANT* a0 = adoArgAt(dp, 0);
            int idx = adoArgToFieldIndex(rs, a0);
            if (idx >= 0 && idx < rs->colCount) {
                adoColFree(&rs->cols[idx]);
                if (idx < rs->colCount - 1) {
                    memmove(&rs->cols[idx], &rs->cols[idx + 1],
                            (size_t)(rs->colCount - idx - 1) * sizeof(AdoCol));
                    for (int r = 0; r < rs->rowCount; r++) {
                        if (rs->rows[r].cells) {
                            adoFreeStr(&rs->rows[r].cells[idx]);
                            memmove(&rs->rows[r].cells[idx], &rs->rows[r].cells[idx + 1],
                                    (size_t)(rs->colCount - idx - 1) * sizeof(wchar_t*));
                        }
                        if (rs->rows[r].orig) {
                            adoFreeStr(&rs->rows[r].orig[idx]);
                            memmove(&rs->rows[r].orig[idx], &rs->rows[r].orig[idx + 1],
                                    (size_t)(rs->colCount - idx - 1) * sizeof(wchar_t*));
                        }
                    }
                }
                rs->colCount--;
                adoRsDestroyFieldCache(rs);
            }
            adoSetEmpty(result);
            return S_OK;
        }
        case FLDS_REFRESH:
            adoSetEmpty(result);
            return S_OK;
        default: break;
    }
    return DISP_E_MEMBERNOTFOUND;
}

// Field ----------------------------------------------------------------------
static HRESULT adoInvokeField(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    AdoRecordset* rs = adoFieldRs(o);
    if (!rs) return DISP_E_MEMBERNOTFOUND;
    int col = o->index;
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) {
        VARIANT* v = adoPutValue(dp);
        if (dispid == FLD_VALUE || dispid == DISPID_VALUE) {
            if (col >= 0 && col < rs->colCount) adoRsSetCellVariant(rs, col, v);
        } else if (dispid == FLD_NAME) {
            wchar_t* owned = NULL;
            const wchar_t* s = adoArgStrCached(v, &owned);
            if (s && col >= 0 && col < rs->colCount) {
                adoFreeStr(&rs->cols[col].name);
                rs->cols[col].name = adoDup(s);
            }
            if (owned) free(owned);
        }
        return S_OK;
    }
    if (dispid == DISPID_VALUE) dispid = FLD_VALUE;
    switch (dispid) {
        case FLD_NAME:
            if (col >= 0 && col < rs->colCount)
                adoSetBstr(result, rs->cols[col].name ? rs->cols[col].name : L"");
            else adoSetBstr(result, L"");
            return S_OK;
        case FLD_VALUE: {
            if (col < 0 || col >= rs->colCount ||
                !rs->rows || rs->curRow < 0 || rs->curRow >= rs->rowCount) {
                adoSetNull(result);
                return S_OK;
            }
            const wchar_t* cell = rs->rows[rs->curRow].cells[col];
            if (!cell) adoSetNull(result); else adoSetBstr(result, cell);
            return S_OK;
        }
        case FLD_TYPE:
            adoSetInt(result, (col >= 0 && col < rs->colCount) ? rs->cols[col].type : 202);
            return S_OK;
        case FLD_DEFINEDSIZE:
            adoSetInt(result, (col >= 0 && col < rs->colCount) ? rs->cols[col].definedSize : 0);
            return S_OK;
        case FLD_ACTUALSIZE: {
            long n = 0;
            if (col >= 0 && col < rs->colCount && rs->rows && rs->curRow >= 0 && rs->curRow < rs->rowCount) {
                const wchar_t* cell = rs->rows[rs->curRow].cells[col];
                if (cell) n = (long)wcslen(cell);
            }
            adoSetInt(result, n);
            return S_OK;
        }
        case FLD_ATTRIBUTES:
            adoSetInt(result, (col >= 0 && col < rs->colCount) ? rs->cols[col].attributes : 0);
            return S_OK;
        case FLD_NUMERICSCALE:
        case FLD_PRECISION:
            adoSetInt(result, 0);
            return S_OK;
        case FLD_ORIGINALVALUE:
        case FLD_UNDERLYINGVALUE: {
            const wchar_t* cell = NULL;
            if (col >= 0 && col < rs->colCount && rs->rows && rs->curRow >= 0 && rs->curRow < rs->rowCount) {
                AdoRow* row = &rs->rows[rs->curRow];
                cell = row->orig ? row->orig[col] : row->cells[col];
            }
            if (!cell) adoSetNull(result); else adoSetBstr(result, cell);
            return S_OK;
        }
        case FLD_STATUS:
            adoSetInt(result, 0);
            return S_OK;
        case FLD_PROPERTIES: {
            AdoField* f = (AdoField*)o;
            adoSetObjResult(result, adoGetEmptyPropsCache(&f->propsCache, o));
            return S_OK;
        }
        case FLD_APPENDCHUNK: {
            VARIANT* a0 = adoArgAt(dp, 0);
            if (col >= 0 && col < rs->colCount && rs->rows && rs->curRow >= 0 && rs->curRow < rs->rowCount) {
                wchar_t* part = adoVariantToNewStr(a0);
                AdoRow* row = &rs->rows[rs->curRow];
                if (part) {
                    if (row->cells[col]) {
                        AdoStr s; asInit(&s); asAdd(&s, row->cells[col]); asAdd(&s, part);
                        adoFreeStr(&row->cells[col]);
                        row->cells[col] = adoDup(s.p ? s.p : L"");
                        asFree(&s);
                    } else {
                        row->cells[col] = adoDup(part);
                    }
                    free(part);
                }
            }
            adoSetInt(result, 0);
            return S_OK;
        }
        case FLD_GETCHUNK: {
            VARIANT* a0 = adoArgAt(dp, 0);
            long n = adoArgLong(a0, -1);
            wchar_t* s = NULL;
            if (col >= 0 && col < rs->colCount && rs->rows && rs->curRow >= 0 && rs->curRow < rs->rowCount &&
                rs->rows[rs->curRow].cells[col]) {
                const wchar_t* cell = rs->rows[rs->curRow].cells[col];
                size_t len = wcslen(cell);
                if (n < 0 || (size_t)n > len) n = (long)len;
                s = (wchar_t*)calloc((size_t)n + 1, sizeof(wchar_t));
                if (s) wmemcpy(s, cell, (size_t)n);
            }
            if (s) { adoSetBstr(result, s); free(s); } else adoSetEmpty(result);
            return S_OK;
        }
        default: break;
    }
    return DISP_E_MEMBERNOTFOUND;
}

// Command / Parameters -------------------------------------------------------
static HRESULT adoExecuteCommand(AdoCommand* cmd, VARIANT* result) {
    if (!cmd) return E_FAIL;
    AdoConnection* cn = adoConnOf(cmd->activeConn);
    if (!cn) { adoSetEmpty(result); return E_FAIL; }
    if (cn->state != 1 && !adoConnOpenString(cn, cn->connStr)) return E_FAIL;
    wchar_t* sql = adoSubstituteParams(cmd, cmd->commandText ? cmd->commandText : L"");
    if (!sql) return E_OUTOFMEMORY;
    AdoRecordset* rs = (AdoRecordset*)adoNewObj(ADO_K_RS, 0);
    if (!rs) { free(sql); return E_OUTOFMEMORY; }
    adoAddRef((AdoObj*)cn);
    rs->conn = (AdoObj*)cn;
    adoRsSetSource(rs, sql);
    int ok = adoConnQuery(cn, sql, rs);
    if (!ok) {
        long affected = 0;
        ok = adoConnExecSql(cn, sql, &affected);
        rs->state = 0;
    }
    free(sql);
    if (!ok) {
        adoRelease((AdoObj*)rs);
        adoSetEmpty(result);
        return E_FAIL;
    }
    vb6_ComRememberProgID(rs, L"ADODB.Recordset");
    adoSetOwnedObjResult(result, (AdoObj*)rs);
    return S_OK;
}

static HRESULT adoInvokeCommand(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    AdoCommand* cmd = (AdoCommand*)o;
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) {
        VARIANT* v = adoPutValue(dp);
        switch (dispid) {
            case CMD_ACTIVECONNECTION: {
                AdoObj* cn = NULL;
                if (v && v->vt == VT_DISPATCH && v->pdispVal && v->pdispVal->lpVtbl == &g_adoVtbl)
                    cn = (AdoObj*)v->pdispVal;
                if (cmd->activeConn) adoRelease(cmd->activeConn);
                cmd->activeConn = cn;
                if (cn) adoAddRef(cn);
                break;
            }
            case CMD_COMMANDTEXT: {
                wchar_t* owned = NULL;
                const wchar_t* s = adoArgStrCached(v, &owned);
                adoFreeStr(&cmd->commandText);
                cmd->commandText = adoDup(s ? s : L"");
                if (owned) free(owned);
                break;
            }
            case CMD_COMMANDTYPE: cmd->commandType = (int)adoArgLong(v, cmd->commandType); break;
            case CMD_COMMANDTIMEOUT: cmd->commandTimeout = (int)adoArgLong(v, cmd->commandTimeout); break;
            case CMD_PREPARED: cmd->prepared = (int)adoArgLong(v, cmd->prepared); break;
            case CMD_NAME: break;
            default: break;
        }
        return S_OK;
    }
    switch (dispid) {
        case CMD_ACTIVECONNECTION:
            if (cmd->activeConn) adoSetObjResult(result, cmd->activeConn); else adoSetEmpty(result);
            return S_OK;
        case CMD_COMMANDTEXT:
            adoSetBstr(result, cmd->commandText ? cmd->commandText : L"");
            return S_OK;
        case CMD_COMMANDTYPE:
            adoSetInt(result, cmd->commandType);
            return S_OK;
        case CMD_COMMANDTIMEOUT:
            adoSetInt(result, cmd->commandTimeout);
            return S_OK;
        case CMD_PARAMETERS:
            adoSetObjResult(result, adoGetParamsCache(cmd));
            return S_OK;
        case CMD_EXECUTE:
            return adoExecuteCommand(cmd, result);
        case CMD_CREATEPARAMETER: {
            VARIANT* a0 = adoArgAt(dp, 0);
            VARIANT* a1 = adoArgAt(dp, 1);
            VARIANT* a2 = adoArgAt(dp, 2);
            VARIANT* a3 = adoArgAt(dp, 3);
            VARIANT* a4 = adoArgAt(dp, 4);
            wchar_t* oName = NULL;
            const wchar_t* name = adoArgStrCached(a0, &oName);
            wchar_t* oVal = NULL;
            const wchar_t* val = adoArgStrCached(a4, &oVal);
            AdoObj* p = adoNewObj(ADO_K_PARAM, 0);
            if (!p) { if (oName) free(oName); if (oVal) free(oVal); return E_OUTOFMEMORY; }
            AdoCommand* holder = (AdoCommand*)calloc(1, sizeof(AdoCommand));
            if (holder) {
                holder->base.kind = ADO_K_COMMAND; // marker for adoParamCmd (lpVtbl stays NULL)
                adoParamsAdd(holder, name, (int)adoArgLong(a1, 202), (int)adoArgLong(a2, 1),
                             adoArgLong(a3, 0), 0, 0, val);
            }
            p->owner = (AdoObj*)holder;
            p->index = 0;
            vb6_ComRememberProgID(p, L"ADODB.Parameter");
            if (oName) free(oName); if (oVal) free(oVal);
            adoSetOwnedObjResult(result, p);
            return S_OK;
        }
        case CMD_PREPARED:
            adoSetBool(result, cmd->prepared);
            return S_OK;
        case CMD_NAME:
            adoSetBstr(result, L"");
            return S_OK;
        case CMD_STATE:
            adoSetInt(result, cmd->state);
            return S_OK;
        case CMD_CANCEL:
            adoSetEmpty(result);
            return S_OK;
        case CMD_PROPERTIES:
            adoSetObjResult(result, adoGetEmptyPropsCache(&cmd->propsCache, o));
            return S_OK;
        default: break;
    }
    return DISP_E_MEMBERNOTFOUND;
}

static HRESULT adoInvokeParams(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    AdoCommand* cmd = adoParamsCmd(o);
    if (!cmd) return DISP_E_MEMBERNOTFOUND;
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) return S_OK;
    if (dispid == DISPID_VALUE || dispid == PS_ITEM) {
        VARIANT* a0 = adoArgAt(dp, 0);
        int idx = -1;
        if (a0 && a0->vt == VT_BSTR && a0->bstrVal) {
            for (int i = 0; i < cmd->paramCount; i++)
                if (_wcsicmp(cmd->params[i].name, a0->bstrVal) == 0) { idx = i; break; }
        } else idx = (int)adoArgLong(a0, -1);
        AdoObj* p = adoParamsGetObj(cmd, idx);
        if (p) adoSetObjResult(result, p);
        else adoSetEmpty(result);
        return S_OK;
    }
    switch (dispid) {
        case PS_COUNT:
            adoSetInt(result, cmd->paramCount);
            return S_OK;
        case PS_APPEND: {
            VARIANT* a0 = adoArgAt(dp, 0);
            if (a0 && (a0->vt == VT_DISPATCH || a0->vt == VT_UNKNOWN) && a0->pdispVal) {
                AdoObj* po = (AdoObj*)a0->pdispVal;
                if (po->lpVtbl == &g_adoVtbl && po->kind == ADO_K_PARAM) {
                    AdoCommand* holder = adoCmdOf(po->owner);
                    if (holder && holder->paramCount > 0) {
                        AdoParamInfo* src = &holder->params[0];
                        AdoParamInfo* dst = adoParamsAdd(cmd, src->name, src->type, src->direction,
                                                         src->size, src->precision, src->numericScale, src->value);
                        (void)dst;
                    }
                }
            } else {
                VARIANT* a1 = adoArgAt(dp, 1);
                VARIANT* a2 = adoArgAt(dp, 2);
                VARIANT* a3 = adoArgAt(dp, 3);
                VARIANT* a4 = adoArgAt(dp, 4);
                wchar_t* oName = NULL; wchar_t* oVal = NULL;
                const wchar_t* name = adoArgStrCached(a0, &oName);
                const wchar_t* val = adoArgStrCached(a4, &oVal);
                adoParamsAdd(cmd, name, (int)adoArgLong(a1, 202), (int)adoArgLong(a2, 1),
                             adoArgLong(a3, 0), 0, 0, val);
                if (oName) free(oName); if (oVal) free(oVal);
            }
            adoSetEmpty(result);
            return S_OK;
        }
        case PS_DELETE: {
            VARIANT* a0 = adoArgAt(dp, 0);
            int idx = -1;
            if (a0 && a0->vt == VT_BSTR && a0->bstrVal) {
                for (int i = 0; i < cmd->paramCount; i++)
                    if (_wcsicmp(cmd->params[i].name, a0->bstrVal) == 0) { idx = i; break; }
            } else idx = (int)adoArgLong(a0, -1);
            if (idx >= 0 && idx < cmd->paramCount) {
                adoFreeStr(&cmd->params[idx].value);
                if (idx < cmd->paramCount - 1)
                    memmove(&cmd->params[idx], &cmd->params[idx + 1],
                            (size_t)(cmd->paramCount - idx - 1) * sizeof(AdoParamInfo));
                cmd->paramCount--;
            }
            adoSetEmpty(result);
            return S_OK;
        }
        case PS_REFRESH:
            adoSetEmpty(result);
            return S_OK;
        default: break;
    }
    return DISP_E_MEMBERNOTFOUND;
}

static AdoParamInfo* adoParamInfoOf(AdoObj* o) {
    if (!o || o->kind != ADO_K_PARAM) return NULL;
    AdoCommand* holder = adoCmdOf(o->owner);
    if (!holder) return NULL;
    if (o->index >= 0 && o->index < holder->paramCount) return &holder->params[o->index];
    return NULL;
}

static HRESULT adoInvokeParam(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    AdoParamInfo* pi = adoParamInfoOf(o);
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) {
        if (!pi) return S_OK;
        VARIANT* v = adoPutValue(dp);
        switch (dispid) {
            case P_NAME: {
                wchar_t* owned = NULL;
                const wchar_t* s = adoArgStrCached(v, &owned);
                if (s) { wcsncpy(pi->name, s, 127); pi->name[127] = 0; }
                if (owned) free(owned);
                break;
            }
            case P_VALUE: {
                wchar_t* s = adoVariantToNewStr(v);
                adoFreeStr(&pi->value);
                pi->value = s;
                break;
            }
            case P_TYPE: pi->type = (int)adoArgLong(v, pi->type); break;
            case P_DIRECTION: pi->direction = (int)adoArgLong(v, pi->direction); break;
            case P_SIZE: pi->size = adoArgLong(v, pi->size); break;
            case P_PRECISION: pi->precision = (int)adoArgLong(v, pi->precision); break;
            case P_NUMERICSCALE: pi->numericScale = (int)adoArgLong(v, pi->numericScale); break;
            default: break;
        }
        return S_OK;
    }
    switch (dispid) {
        case DISPID_VALUE:
        case P_VALUE:
            if (pi && pi->value) adoSetBstr(result, pi->value); else adoSetNull(result);
            return S_OK;
        case P_NAME: adoSetBstr(result, pi ? pi->name : L""); return S_OK;
        case P_TYPE: adoSetInt(result, pi ? pi->type : 202); return S_OK;
        case P_DIRECTION: adoSetInt(result, pi ? pi->direction : 1); return S_OK;
        case P_SIZE: adoSetInt(result, pi ? pi->size : 0); return S_OK;
        case P_PRECISION: adoSetInt(result, pi ? pi->precision : 0); return S_OK;
        case P_NUMERICSCALE: adoSetInt(result, pi ? pi->numericScale : 0); return S_OK;
        case P_ATTRIBUTES: adoSetInt(result, 0); return S_OK;
        case P_PROPERTIES: adoSetObjResult(result, NULL); return S_OK;
        default: break;
    }
    return DISP_E_MEMBERNOTFOUND;
}

static HRESULT adoInvokeErrors(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    AdoConnection* c = adoErrorsConn(o);
    if (!c) return DISP_E_MEMBERNOTFOUND;
    if (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) return S_OK;
    if (dispid == DISPID_VALUE || dispid == ERRS_ITEM) {
        VARIANT* a0 = adoArgAt(dp, 0);
        int idx = (int)adoArgLong(a0, -1);
        if (idx < 0 || idx >= c->errCount) { adoSetEmpty(result); return S_OK; }
        AdoObj* er = adoNewObj(ADO_K_ERROR, 0);
        if (!er) return E_OUTOFMEMORY;
        er->owner = (AdoObj*)c;
        er->index = idx;
        vb6_ComRememberProgID(er, L"ADODB.Error");
        adoSetOwnedObjResult(result, er);
        return S_OK;
    }
    switch (dispid) {
        case ERRS_COUNT: adoSetInt(result, c->errCount); return S_OK;
        case ERRS_CLEAR: c->errCount = 0; adoSetEmpty(result); return S_OK;
        case ERRS_REFRESH: adoSetEmpty(result); return S_OK;
        default: break;
    }
    return DISP_E_MEMBERNOTFOUND;
}

static HRESULT adoInvokeError(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    AdoConnection* c = adoErrorConn(o);
    if (!c || o->index < 0 || o->index >= c->errCount) return DISP_E_MEMBERNOTFOUND;
    if (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) return S_OK;
    AdoErrorInfo* e = &c->errors[o->index];
    switch (dispid) {
        case ERR_NUMBER: adoSetInt(result, e->number); return S_OK;
        case ERR_DESCRIPTION: adoSetBstr(result, e->desc); return S_OK;
        case ERR_SOURCE: adoSetBstr(result, e->source); return S_OK;
        case ERR_SQLSTATE: adoSetBstr(result, e->sqlstate); return S_OK;
        case ERR_NATIVEERROR: adoSetInt(result, 0); return S_OK;
        case ERR_HELPCONTEXT: adoSetInt(result, 0); return S_OK;
        case ERR_HELPFILE: adoSetBstr(result, L""); return S_OK;
        case ERR_PROPERTIES: adoSetObjResult(result, NULL); return S_OK;
        default: break;
    }
    return DISP_E_MEMBERNOTFOUND;
}

static HRESULT adoInvokeProps(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    (void)o; (void)flags; (void)dp;
    if (dispid == DISPID_VALUE || dispid == PRS_ITEM) { adoSetEmpty(result); return S_OK; }
    if (dispid == PRS_COUNT) { adoSetInt(result, 0); return S_OK; }
    if (dispid == PRS_REFRESH) { adoSetEmpty(result); return S_OK; }
    return DISP_E_MEMBERNOTFOUND;
}

static HRESULT adoInvokeProp(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    (void)o; (void)flags; (void)dp;
    switch (dispid) {
        case PR_NAME: adoSetBstr(result, L""); return S_OK;
        case PR_VALUE: adoSetEmpty(result); return S_OK;
        case PR_TYPE: adoSetInt(result, 0); return S_OK;
        case PR_ATTRIBUTES: adoSetInt(result, 0); return S_OK;
        default: break;
    }
    return DISP_E_MEMBERNOTFOUND;
}

static HRESULT adoInvokeStream(AdoObj* o, DISPID dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    AdoStream* s = (AdoStream*)o;
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) {
        VARIANT* v = adoPutValue(dp);
        switch (dispid) {
            case ST_TYPE: s->type = (int)adoArgLong(v, s->type); break;
            case ST_CHARSET: s->charset = (int)adoArgLong(v, s->charset); break;
            case ST_POSITION: {
                size_t p = (size_t)adoArgLong(v, 0);
                if (p > s->size) p = s->size;
                s->pos = p;
                s->eos = (s->pos >= s->size);
                break;
            }
            case ST_LINESEPARATOR: s->lineSeparator = (int)adoArgLong(v, s->lineSeparator); break;
            default: break;
        }
        return S_OK;
    }
    switch (dispid) {
        case ST_OPEN: {
            VARIANT* a0 = adoArgAt(dp, 0);
            wchar_t* owned = NULL;
            const wchar_t* src = adoArgStrCached(a0, &owned);
            if (src && *src) { adoFreeStr(&s->path); s->path = adoDup(src); }
            if (owned) free(owned);
            s->state = 1;
            s->pos = 0;
            s->eos = (s->size == 0);
            adoSetEmpty(result);
            return S_OK;
        }
        case ST_CLOSE:
            s->state = 0;
            adoSetEmpty(result);
            return S_OK;
        case ST_LOADFROMFILE: {
            VARIANT* a0 = adoArgAt(dp, 0);
            wchar_t* owned = NULL;
            const wchar_t* path = adoArgStrCached(a0, &owned);
            int ok = 0;
            if (path && *path) {
                FILE* f = _wfopen(path, L"rb");
                if (f) {
                    fseek(f, 0, SEEK_END);
                    long n = ftell(f);
                    fseek(f, 0, SEEK_SET);
                    if (n >= 0) {
                        if (s->data) free(s->data);
                        s->data = NULL; s->size = s->cap = s->pos = 0;
                        if (n > 0) {
                            s->data = (unsigned char*)malloc((size_t)n);
                            if (s->data && fread(s->data, 1, (size_t)n, f) == (size_t)n) {
                                s->size = s->cap = (size_t)n;
                                ok = 1;
                            }
                        } else ok = 1;
                    }
                    fclose(f);
                }
                adoFreeStr(&s->path);
                s->path = adoDup(path);
            }
            if (owned) free(owned);
            s->state = 1;
            s->pos = 0;
            s->eos = (s->size == 0);
            if (!ok) return E_FAIL;
            adoSetEmpty(result);
            return S_OK;
        }
        case ST_SAVETOFILE: {
            VARIANT* a0 = adoArgAt(dp, 0);
            wchar_t* owned = NULL;
            const wchar_t* path = adoArgStrCached(a0, &owned);
            int ok = 0;
            if (path && *path) {
                FILE* f = _wfopen(path, L"wb");
                if (f) {
                    if (s->size == 0 || fwrite(s->data, 1, s->size, f) == s->size) ok = 1;
                    fclose(f);
                }
            }
            if (owned) free(owned);
            if (!ok) return E_FAIL;
            adoSetEmpty(result);
            return S_OK;
        }
        case ST_WRITETEXT: {
            VARIANT* a0 = adoArgAt(dp, 0);
            wchar_t* owned = NULL;
            const wchar_t* text = adoArgStrCached(a0, &owned);
            if (text) {
                if (s->type == 0) s->type = 2;
                if (s->charset == 0) s->charset = 1200;
                size_t n = 0;
                unsigned char* bytes = adoTextEncode(text, s->charset, &n);
                if (bytes) {
                    adoStreamAppendBytes(s, bytes, n);
                    free(bytes);
                }
            }
            if (owned) free(owned);
            adoSetEmpty(result);
            return S_OK;
        }
        case ST_READTEXT: {
            VARIANT* a0 = adoArgAt(dp, 0);
            long want = adoArgLong(a0, -1);
            if (s->type == 0) s->type = 2;
            if (s->charset == 0) s->charset = 1200;
            if (s->pos > s->size) s->pos = s->size;
            size_t avail = s->size - s->pos;
            size_t take = avail;
            if (want >= 0) {
                if (s->charset == 1200) {
                    size_t maxChars = take / sizeof(wchar_t);
                    if ((size_t)want < maxChars) take = (size_t)want * sizeof(wchar_t);
                } else if ((size_t)want < take) {
                    take = (size_t)want;
                }
            }
            wchar_t* text = adoTextDecode(s->data ? s->data + s->pos : NULL, take, s->charset, NULL);
            s->pos += take;
            s->eos = (s->pos >= s->size);
            if (text) { adoSetBstr(result, text); free(text); }
            else adoSetBstr(result, L"");
            return S_OK;
        }
        case ST_READ: {
            VARIANT* a0 = adoArgAt(dp, 0);
            long want = adoArgLong(a0, -1);
            if (s->pos > s->size) s->pos = s->size;
            size_t avail = s->size - s->pos;
            size_t take = avail;
            if (want >= 0 && (size_t)want < take) take = (size_t)want;
            wchar_t* text = adoTextDecode(s->data ? s->data + s->pos : NULL, take, 936, NULL);
            s->pos += take;
            s->eos = (s->pos >= s->size);
            if (text) { adoSetBstr(result, text); free(text); }
            else adoSetBstr(result, L"");
            return S_OK;
        }
        case ST_WRITE: {
            VARIANT* a0 = adoArgAt(dp, 0);
            wchar_t* owned = NULL;
            const wchar_t* text = adoArgStrCached(a0, &owned);
            if (text) {
                UINT cp = 936;
                int need = WideCharToMultiByte(cp, 0, text, -1, NULL, 0, NULL, NULL);
                if (need > 0) {
                    unsigned char* bb = (unsigned char*)malloc((size_t)(need - 1));
                    if (bb) {
                        WideCharToMultiByte(cp, 0, text, -1, (char*)bb, need - 1, NULL, NULL);
                        adoStreamAppendBytes(s, bb, (size_t)(need - 1));
                        free(bb);
                    }
                }
            }
            if (owned) free(owned);
            adoSetEmpty(result);
            return S_OK;
        }
        case ST_COPYTO: {
            VARIANT* a0 = adoArgAt(dp, 0);
            VARIANT* a1 = adoArgAt(dp, 1);
            long n = adoArgLong(a1, -1);
            if (a0 && (a0->vt == VT_DISPATCH || a0->vt == VT_UNKNOWN) && a0->pdispVal) {
                AdoObj* dst = (AdoObj*)a0->pdispVal;
                AdoStream* ds = dst->lpVtbl == &g_adoVtbl ? adoStreamOf(dst) : NULL;
                if (ds) {
                    if (s->pos > s->size) s->pos = s->size;
                    size_t avail = s->size - s->pos;
                    size_t take = (n >= 0 && (size_t)n < avail) ? (size_t)n : avail;
                    if (s->data) {
                        adoStreamAppendBytes(ds, s->data + s->pos, take);
                        s->pos += take;
                        ds->pos = ds->size;
                    }
                    s->eos = (s->pos >= s->size);
                }
            }
            adoSetEmpty(result);
            return S_OK;
        }
        case ST_FLUSH:
        case ST_CANCEL:
            adoSetEmpty(result);
            return S_OK;
        case ST_SETEOS:
            if (s->pos <= s->size) s->size = s->pos;
            s->eos = 1;
            adoSetEmpty(result);
            return S_OK;
        case ST_TYPE: adoSetInt(result, s->type ? s->type : 2); return S_OK;
        case ST_CHARSET: adoSetInt(result, s->charset ? s->charset : 1200); return S_OK;
        case ST_SIZE: adoSetInt(result, (long)s->size); return S_OK;
        case ST_POSITION: adoSetInt(result, (long)s->pos); return S_OK;
        case ST_EOS: adoSetBool(result, s->pos >= s->size); return S_OK;
        case ST_MODE: adoSetInt(result, s->mode); return S_OK;
        case ST_STATE: adoSetInt(result, s->state ? 1 : 0); return S_OK;
        case ST_LINESEPARATOR: adoSetInt(result, s->lineSeparator ? s->lineSeparator : 13); return S_OK;
        default: break;
    }
    return DISP_E_MEMBERNOTFOUND;
}

// ---------------------------------------------------------------------------
// IDispatch plumbing
// ---------------------------------------------------------------------------
static HRESULT STDMETHODCALLTYPE ado_QI(IUnknown* This, REFIID riid, void** ppv) {
    (void)riid;
    if (!ppv) return E_POINTER;
    *ppv = NULL;
    // Native ADO pseudo objects stand in for the whole ADODB coclass/interface
    // family; accept interface casts for the same object.
    *ppv = This;
    adoAddRef((AdoObj*)This);
    return S_OK;
}
static ULONG STDMETHODCALLTYPE ado_AddRef(IUnknown* This) {
    AdoObj* o = (AdoObj*)This;
    if (!o) return 0;
    LONG r = InterlockedIncrement(&o->ref);
    if (o->persistent && r >= 2) adoPinOwner(o);
    return (ULONG)r;
}
static ULONG STDMETHODCALLTYPE ado_Release(IUnknown* This) {
    AdoObj* o = (AdoObj*)This;
    if (!o) return 0;
    if (o->persistent) {
        LONG r = InterlockedDecrement(&o->ref);
        if (r < 1) InterlockedExchange(&o->ref, 1);
        if (r <= 1) adoUnpinOwner(o);
        return (ULONG)(r < 1 ? 1 : r);
    }
    LONG r = InterlockedDecrement(&o->ref);
    if (r <= 0) { adoFreeObj(o); return 0; }
    return (ULONG)r;
}
static HRESULT STDMETHODCALLTYPE ado_GetTypeInfoCount(IDispatch* This, UINT* p) {
    (void)This;
    if (p) *p = 0;
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE ado_GetTypeInfo(IDispatch* This, UINT i, LCID l, ITypeInfo** p) {
    (void)This; (void)i; (void)l;
    if (p) *p = NULL;
    return E_NOTIMPL;
}
static HRESULT STDMETHODCALLTYPE ado_GetIDsOfNames(IDispatch* This, REFIID riid, LPOLESTR* names,
                                                   UINT cNames, LCID lcid, DISPID* dispids) {
    (void)riid; (void)lcid;
    AdoObj* o = (AdoObj*)This;
    if (!names || !dispids) return E_POINTER;
    int n = 0;
    const wchar_t* const* tbl = adoNameTableOf(o->kind, &n);
    for (UINT i = 0; i < cNames; i++) {
        if (names[i] && _wcsicmp(names[i], L"_NewEnum") == 0) {
            dispids[i] = (DISPID)-4;
            continue;
        }
        int d = (tbl && names[i]) ? adoLookupName(tbl, n, names[i]) : 0;
        // Recordset / Field treat unknown property names as member access only via
        // Fields collection in cgen (rs!x goes through vb6_DictAccess); still answer
        // the documented Item default.
        dispids[i] = d ? (DISPID)d : DISPID_UNKNOWN;
    }
    return S_OK;
}

static HRESULT STDMETHODCALLTYPE ado_Invoke(IDispatch* This, DISPID dispid, REFIID riid, LCID lcid,
                                            WORD flags, DISPPARAMS* dp, VARIANT* result,
                                            EXCEPINFO* excep, UINT* argErr) {
    (void)riid; (void)lcid; (void)excep; (void)argErr;
    AdoObj* o = (AdoObj*)This;
    if (!o) return E_POINTER;
    if (result) VariantInit(result);
    HRESULT hr;
    switch (o->kind) {
        case ADO_K_CONN:    hr = adoInvokeConnection(o, dispid, flags, dp, result); break;
        case ADO_K_RS:
        case ADO_K_RECORD:  hr = adoInvokeRecordset(o, dispid, flags, dp, result); break;
        case ADO_K_FIELDS:  hr = adoInvokeFields(o, dispid, flags, dp, result); break;
        case ADO_K_FIELD:   hr = adoInvokeField(o, dispid, flags, dp, result); break;
        case ADO_K_COMMAND: hr = adoInvokeCommand(o, dispid, flags, dp, result); break;
        case ADO_K_PARAMS:  hr = adoInvokeParams(o, dispid, flags, dp, result); break;
        case ADO_K_PARAM:   hr = adoInvokeParam(o, dispid, flags, dp, result); break;
        case ADO_K_ERRORS:  hr = adoInvokeErrors(o, dispid, flags, dp, result); break;
        case ADO_K_ERROR:   hr = adoInvokeError(o, dispid, flags, dp, result); break;
        case ADO_K_PROPS:   hr = adoInvokeProps(o, dispid, flags, dp, result); break;
        case ADO_K_PROP:    hr = adoInvokeProp(o, dispid, flags, dp, result); break;
        case ADO_K_STREAM:  hr = adoInvokeStream(o, dispid, flags, dp, result); break;
        default: hr = DISP_E_MEMBERNOTFOUND; break;
    }
    return hr;
}

static const IDispatchVtbl g_adoVtbl = {
    (HRESULT (STDMETHODCALLTYPE*)(IUnknown*, REFIID, void**))ado_QI,
    (ULONG (STDMETHODCALLTYPE*)(IUnknown*))ado_AddRef,
    (ULONG (STDMETHODCALLTYPE*)(IUnknown*))ado_Release,
    ado_GetTypeInfoCount,
    ado_GetTypeInfo,
    ado_GetIDsOfNames,
    ado_Invoke
};

// ---------------------------------------------------------------------------
// Destruction
// ---------------------------------------------------------------------------
static void adoFreeObj(AdoObj* o) {
    if (!o) return;
    switch (o->kind) {
        case ADO_K_CONN: {
            AdoConnection* c = (AdoConnection*)o;
            if (c->hDbc) { A_SQLDisconnect(c->hDbc); A_SQLFreeHandle(SQL_HANDLE_DBC, c->hDbc); }
            if (c->hEnv) { A_SQLFreeHandle(SQL_HANDLE_ENV, c->hEnv); }
            free(c->errors);
            if (c->errorsCache) { AdoObj* x = c->errorsCache; c->errorsCache = NULL; if (x->ownerPinned) adoUnpinOwner(x); x->persistent = 0; x->ref = 0; adoFreeObj(x); }
            if (c->propsCache) { AdoObj* x = c->propsCache; c->propsCache = NULL; if (x->ownerPinned) adoUnpinOwner(x); x->persistent = 0; x->ref = 0; adoFreeObj(x); }
            break;
        }
        case ADO_K_RS:
        case ADO_K_RECORD: {
            AdoRecordset* rs = (AdoRecordset*)o;
            adoRsClearData(rs, 1);
            adoRsDestroyFieldCache(rs);
            if (rs->propsCache) { AdoObj* x = rs->propsCache; rs->propsCache = NULL; x->persistent = 0; x->ref = 0; adoFreeObj(x); }
            if (rs->conn) adoRelease(rs->conn);
            adoFreeStr(&rs->source);
            adoFreeStr(&rs->table);
            adoFreeStr(&rs->filter);
            adoFreeStr(&rs->sort);
            break;
        }
        case ADO_K_COMMAND: {
            AdoCommand* cmd = (AdoCommand*)o;
            if (cmd->activeConn) adoRelease(cmd->activeConn);
            adoFreeStr(&cmd->commandText);
            for (int i = 0; i < cmd->paramCount; i++) adoFreeStr(&cmd->params[i].value);
            free(cmd->params);
            if (cmd->paramObjs) {
                for (int i = 0; i < cmd->paramObjCap; i++) {
                    if (cmd->paramObjs[i]) { AdoObj* x = cmd->paramObjs[i]; if (x->ownerPinned) adoUnpinOwner(x); x->persistent = 0; x->ref = 0; adoFreeObj(x); }
                }
                free(cmd->paramObjs);
            }
            if (cmd->paramsCache) { AdoObj* x = cmd->paramsCache; cmd->paramsCache = NULL; if (x->ownerPinned) adoUnpinOwner(x); x->persistent = 0; x->ref = 0; adoFreeObj(x); }
            if (cmd->propsCache) { AdoObj* x = cmd->propsCache; cmd->propsCache = NULL; if (x->ownerPinned) adoUnpinOwner(x); x->persistent = 0; x->ref = 0; adoFreeObj(x); }
            break;
        }
        case ADO_K_PARAM: {
            // standalone parameter created by Command.CreateParameter owns a tiny holder
            AdoObj* owner = o->owner;
            if (owner && owner != NULL) {
                AdoCommand* holder = (AdoCommand*)owner;
                // Only free if it looks like our standalone mini holder: its base.lpVtbl is NULL.
                if (holder->base.lpVtbl == NULL) {
                    for (int i = 0; i < holder->paramCount; i++) adoFreeStr(&holder->params[i].value);
                    free(holder->params);
                    free(holder);
                }
            }
            break;
        }
        case ADO_K_STREAM: {
            AdoStream* s = (AdoStream*)o;
            if (s->data) free(s->data);
            adoFreeStr(&s->path);
            if (s->propsCache) { AdoObj* x = s->propsCache; s->propsCache = NULL; x->persistent = 0; x->ref = 0; adoFreeObj(x); }
            break;
        }
        case ADO_K_FIELDS: {
            AdoFields* f = (AdoFields*)o;
            if (f->propsCache) { AdoObj* x = f->propsCache; f->propsCache = NULL; x->persistent = 0; x->ref = 0; adoFreeObj(x); }
            break;
        }
        case ADO_K_FIELD: {
            AdoField* f = (AdoField*)o;
            if (f->propsCache) { AdoObj* x = f->propsCache; f->propsCache = NULL; x->persistent = 0; x->ref = 0; adoFreeObj(x); }
            break;
        }
        case ADO_K_PARAMS: {
            AdoParams* p = (AdoParams*)o;
            if (p->propsCache) { AdoObj* x = p->propsCache; p->propsCache = NULL; x->persistent = 0; x->ref = 0; adoFreeObj(x); }
            break;
        }
        default:
            break;
    }
    free(o);
}

// ---------------------------------------------------------------------------
// Public constructors / factory
// ---------------------------------------------------------------------------
static AdoObj* adoNewConnection(void) {
    AdoConnection* c = (AdoConnection*)adoNewObj(ADO_K_CONN, 0);
    if (!c) return NULL;
    c->cursorLocation = 2;
    vb6_ComRememberProgID(c, L"ADODB.Connection");
    return (AdoObj*)c;
}

static AdoObj* adoNewRecordset(int kind) {
    AdoRecordset* rs = (AdoRecordset*)adoNewObj(kind, 0);
    if (!rs) return NULL;
    rs->cursorType = 0;
    rs->lockType = 1;
    rs->cursorLocation = 2;
    vb6_ComRememberProgID(rs, kind == ADO_K_RECORD ? L"ADODB.Record" : L"ADODB.Recordset");
    return (AdoObj*)rs;
}

static AdoObj* adoNewCommand(void) {
    AdoCommand* cmd = (AdoCommand*)adoNewObj(ADO_K_COMMAND, 0);
    if (!cmd) return NULL;
    cmd->commandType = 1;
    vb6_ComRememberProgID(cmd, L"ADODB.Command");
    return (AdoObj*)cmd;
}

static AdoObj* adoNewStream(void) {
    AdoStream* s = (AdoStream*)adoNewObj(ADO_K_STREAM, 0);
    if (!s) return NULL;
    s->type = 2;
    s->charset = 1200;
    vb6_ComRememberProgID(s, L"ADODB.Stream");
    return (AdoObj*)s;
}

static AdoObj* adoNewErrorObj(void) {
    AdoObj* o = adoNewObj(ADO_K_ERROR, 0);
    if (o) vb6_ComRememberProgID(o, L"ADODB.Error");
    return o;
}

static AdoObj* adoCreateByClass(const wchar_t* cls) {
    if (!cls) return NULL;
    if (_wcsicmp(cls, L"Connection") == 0) return adoNewConnection();
    if (_wcsicmp(cls, L"Recordset") == 0) return adoNewRecordset(ADO_K_RS);
    if (_wcsicmp(cls, L"Record") == 0) return adoNewRecordset(ADO_K_RECORD);
    if (_wcsicmp(cls, L"Command") == 0) return adoNewCommand();
    if (_wcsicmp(cls, L"Stream") == 0) return adoNewStream();
    if (_wcsicmp(cls, L"Error") == 0) return adoNewErrorObj();
    if (_wcsicmp(cls, L"Parameter") == 0) {
        AdoCommand* holder = (AdoCommand*)calloc(1, sizeof(AdoCommand));
        if (!holder) return NULL;
        holder->base.kind = ADO_K_COMMAND;
        adoParamsAdd(holder, L"", 202, 1, 0, 0, 0, NULL);
        AdoObj* p = adoNewObj(ADO_K_PARAM, 0);
        if (!p) { free(holder); return NULL; }
        p->owner = (AdoObj*)holder;
        p->index = 0;
        vb6_ComRememberProgID(p, L"ADODB.Parameter");
        return p;
    }
    return NULL;
}

// Public API ----------------------------------------------------------------
int32_t vb6_Ado_IsProgramId(const wchar_t* progId) {
    if (!progId) return 0;
    if (_wcsnicmp(progId, L"ADODB.", 6) != 0) return 0;
    const wchar_t* p = progId + 6;
    const wchar_t* dot = wcschr(p, L'.');
    size_t n = dot ? (size_t)(dot - p) : wcslen(p);
    static const wchar_t* const ok[] = {
        L"Connection", L"Recordset", L"Record", L"Command", L"Stream", L"Parameter", L"Error"
    };
    for (int i = 0; i < ADO_ARRAY_COUNT(ok); i++) {
        if (wcslen(ok[i]) == n && _wcsnicmp(ok[i], p, n) == 0) return 1;
    }
    return 0;
}

void* vb6_Ado_NewFromProgId(const wchar_t* progId) {
    if (!vb6_Ado_IsProgramId(progId)) return NULL;
    const wchar_t* p = progId + 6;
    const wchar_t* dot = wcschr(p, L'.');
    size_t n = dot ? (size_t)(dot - p) : wcslen(p);
    wchar_t cls[64];
    if (n >= 64) n = 63;
    wmemcpy(cls, p, n);
    cls[n] = 0;
    return adoCreateByClass(cls);
}

int32_t vb6_Ado_IsClsid(const wchar_t* clsidStr) {
    if (!clsidStr) return 0;
    static const wchar_t* const clsids[] = {
        L"{00000514-0000-0010-8000-00AA006D2EA4}", // Connection
        L"{00000535-0000-0010-8000-00AA006D2EA4}", // Recordset
        L"{00000507-0000-0010-8000-00AA006D2EA4}", // Command
        L"{0000050B-0000-0010-8000-00AA006D2EA4}", // Parameter
        L"{00000541-0000-0010-8000-00AA006D2EA4}", // Error
        L"{00000560-0000-0010-8000-00AA006D2EA4}", // Record
        L"{00000566-0000-0010-8000-00AA006D2EA4}"  // Stream
    };
    for (int i = 0; i < ADO_ARRAY_COUNT(clsids); i++)
        if (_wcsicmp(clsids[i], clsidStr) == 0) return 1;
    return 0;
}

void* vb6_Ado_NewFromClsid(const wchar_t* clsidStr, const wchar_t* className) {
    if (!vb6_Ado_IsClsid(clsidStr) && !(className &&
        (_wcsicmp(className, L"Connection") == 0 || _wcsicmp(className, L"Recordset") == 0 ||
         _wcsicmp(className, L"Command") == 0 || _wcsicmp(className, L"Stream") == 0 ||
         _wcsicmp(className, L"Record") == 0 || _wcsicmp(className, L"Parameter") == 0 ||
         _wcsicmp(className, L"Error") == 0))) return NULL;
    if (className && *className) {
        AdoObj* o = adoCreateByClass(className);
        if (o) return o;
    }
    if (!clsidStr) return NULL;
    if (_wcsicmp(clsidStr, L"{00000514-0000-0010-8000-00AA006D2EA4}") == 0) return adoNewConnection();
    if (_wcsicmp(clsidStr, L"{00000535-0000-0010-8000-00AA006D2EA4}") == 0) return adoNewRecordset(ADO_K_RS);
    if (_wcsicmp(clsidStr, L"{00000507-0000-0010-8000-00AA006D2EA4}") == 0) return adoNewCommand();
    if (_wcsicmp(clsidStr, L"{00000560-0000-0010-8000-00AA006D2EA4}") == 0) return adoNewRecordset(ADO_K_RECORD);
    if (_wcsicmp(clsidStr, L"{00000566-0000-0010-8000-00AA006D2EA4}") == 0) return adoNewStream();
    if (_wcsicmp(clsidStr, L"{00000541-0000-0010-8000-00AA006D2EA4}") == 0) return adoNewErrorObj();
    if (_wcsicmp(clsidStr, L"{0000050B-0000-0010-8000-00AA006D2EA4}") == 0) return adoCreateByClass(L"Parameter");
    return NULL;
}