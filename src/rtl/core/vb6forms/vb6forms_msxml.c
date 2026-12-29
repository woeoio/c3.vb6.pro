// vb6forms_msxml.c — b963: native MSXML object model (version-agnostic).
//
// Implements the main Microsoft XML object model (MSXML 3.0 / 6.0, and the
// legacy Microsoft.XMLDOM / MSXML.* ProgIDs) as in-process raw IDispatch
// objects.  Version suffixes in ProgIDs and coclass names are ignored:
//   Msxml2.DOMDocument{,.2.6,.3.0,.4.0,.5.0,.6.0} / Microsoft.XMLDOM / MSXML.DOMDocument
//   Msxml2.XMLHTTP{,...} / Microsoft.XMLHTTP / Msxml2.ServerXMLHTTP{,...}
//   Msxml2.XSLTemplate{,...} / Msxml2.XMLSchemaCache{,...} / ...
// all map to the same native classes.
//
// Layers:
//   1. DOM tree + XML parser (elements / attributes / text / CDATA / comments /
//      PIs / doctype / entities) + serializer
//   2. XPath subset evaluator (selectNodes / selectSingleNode / XSLT select)
//   3. Minimal XSLT 1.0 engine (templates / apply-templates / value-of /
//      for-each / if / choose / attribute / element / copy / copy-of / text)
//   4. XMLHTTP / ServerXMLHTTP over winhttp.dll (dynamically loaded, no import lib)
//   5. XSLTemplate / XSLProcessor / XMLSchemaCache / MXXMLWriter
//   6. b968: MXNamespaceManager (prefix/URI context stack), XMLParser, legacy
//      MSXML 1.0 SOM (Msxml / XMLDocument / IXMLElement / IXMLElementCollection)
//   7. b969: DSOControl (IDSOControl) and res:// URLs (XMLHTTP / DOMDocument.load)
//
// Raw IDispatch object layout mirrors vb6forms_ado.c / vb6forms_winhttp.c so
// the existing late-binding RTL (vb6_ComCall / vb6_ComGetProp / ...) works
// without special cases.

#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <oleauto.h>
#include <oaidl.h>
#include <ocidl.h>
#include <winhttp.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <wchar.h>
#include <stdarg.h>
#include <stdint.h>
#include <math.h>
#include "vb6com.h"

// vb6rtl_com.c — single owner for VARIANT type conversions (check_variant_to_string_authority)
HRESULT vb6_ComChangeType(VARIANT *dest, const VARIANT *src, VARTYPE want);

#ifndef WINHTTP_FLAG_SECURE_PROTOCOL_TLS1_3
#define WINHTTP_FLAG_SECURE_PROTOCOL_TLS1_3 0x00002000
#endif

// ===========================================================================
// Small utilities
// ===========================================================================

typedef struct MxBuf {
    wchar_t* p;
    int len;
    int cap;
} MxBuf;

static void mxBufInit(MxBuf* b) { b->p = NULL; b->len = 0; b->cap = 0; }
static void mxBufFree(MxBuf* b) { free(b->p); b->p = NULL; b->len = b->cap = 0; }
static void mxBufNeed(MxBuf* b, int extra) {
    if (b->len + extra + 1 <= b->cap) return;
    int nc = b->cap ? b->cap * 2 : 128;
    while (nc < b->len + extra + 1) nc *= 2;
    wchar_t* np = (wchar_t*)realloc(b->p, (size_t)nc * sizeof(wchar_t));
    if (!np) return;
    b->p = np;
    b->cap = nc;
}
static void mxBufPutN(MxBuf* b, const wchar_t* s, int n) {
    if (!s || n <= 0) return;
    mxBufNeed(b, n);
    if (!b->p) return;
    memcpy(b->p + b->len, s, (size_t)n * sizeof(wchar_t));
    b->len += n;
    b->p[b->len] = 0;
}
static void mxBufPut(MxBuf* b, const wchar_t* s) {
    if (s) mxBufPutN(b, s, (int)wcslen(s));
}
static void mxBufPutC(MxBuf* b, wchar_t c) { mxBufPutN(b, &c, 1); }
static void mxBufPutFmt(MxBuf* b, const wchar_t* fmt, ...) {
    wchar_t tmp[512];
    va_list ap;
    va_start(ap, fmt);
    _vsnwprintf(tmp, 511, fmt, ap);
    va_end(ap);
    tmp[511] = 0;
    mxBufPut(b, tmp);
}

static wchar_t* mxDup(const wchar_t* s) {
    if (!s) return NULL;
    size_t n = wcslen(s) + 1;
    wchar_t* d = (wchar_t*)malloc(n * sizeof(wchar_t));
    if (d) memcpy(d, s, n * sizeof(wchar_t));
    return d;
}
static wchar_t* mxDupN(const wchar_t* s, int n) {
    if (!s || n < 0) n = 0;
    wchar_t* d = (wchar_t*)malloc((size_t)(n + 1) * sizeof(wchar_t));
    if (!d) return NULL;
    if (n) memcpy(d, s, (size_t)n * sizeof(wchar_t));
    d[n] = 0;
    return d;
}
static void mxSetStr(wchar_t** dst, const wchar_t* s) {
    wchar_t* d = mxDup(s);
    free(*dst);
    *dst = d;
}
static int mxEq(const wchar_t* a, const wchar_t* b) {
    if (!a) a = L"";
    if (!b) b = L"";
    return _wcsicmp(a, b) == 0;
}
static int mxStarts(const wchar_t* s, const wchar_t* pre) {
    if (!s || !pre) return 0;
    return _wcsnicmp(s, pre, wcslen(pre)) == 0;
}
static int mxEnds(const wchar_t* s, const wchar_t* suf) {
    if (!s || !suf) return 0;
    size_t ls = wcslen(s), lf = wcslen(suf);
    return ls >= lf && _wcsicmp(s + ls - lf, suf) == 0;
}

static BSTR mxBstr(const wchar_t* s) { return SysAllocString(s ? s : L""); }

// ===========================================================================
// Object kinds / base object
// ===========================================================================

#define MX_K_DOC       1
#define MX_K_NODE      2
#define MX_K_NODELIST  3
#define MX_K_ATTRMAP   4
#define MX_K_PARSEERR  5
#define MX_K_SELECTION 6
#define MX_K_XHR       7
#define MX_K_XSLTPL    8
#define MX_K_XSLPROC   9
#define MX_K_SCHEMA    10
#define MX_K_WRITER    11
#define MX_K_IMPL      12
#define MX_K_ERRCOL    13
#define MX_K_ENUM      14
// b968: MXNamespaceManager / XMLParser / legacy MSXML 1.0 SOM (Msxml.XMLDocument)
#define MX_K_LEGDOC    15
#define MX_K_LEGELEM   16
#define MX_K_LEGCOLL   17
#define MX_K_LEGATTR   18
#define MX_K_NSMGR     20
#define MX_K_NSPREFIX  21
#define MX_K_XMLPARSER 22
#define MX_K_DSO       23
// b970: native SAX (SAXXMLReader / SAXAttributes / IVBSAXLocator)
#define MX_K_SAXREADER 24
#define MX_K_SAXATTRS  25
#define MX_K_SAXLOC    26
// b971: ISchema* object model (wraps an XSD node) + collections
#define MX_K_SCHEMAOBJ   27
#define MX_K_SCHEMAICOLL 28
#define MX_K_SCHEMASTRCOLL 29

typedef struct MxObj MxObj;
typedef struct MxNode MxNode;
typedef struct MxDoc MxDoc;

struct MxObj {
    IDispatchVtbl* lpVtbl;
    LONG ref;
    int kind;
    int persistent;
    int ownerPinned;
    MxObj* owner;
};

static const IDispatchVtbl g_mxVtbl;
static void mxFreeObj(MxObj* o);

static void mxPinOwner(MxObj* o) {
    if (o && o->persistent && o->owner && !o->ownerPinned) {
        o->ownerPinned = 1;
        InterlockedIncrement(&o->owner->ref);
    }
}
static void mxUnpinOwner(MxObj* o) {
    if (o && o->ownerPinned) {
        MxObj* ow = o->owner;
        o->ownerPinned = 0;
        if (ow) {
            if (InterlockedDecrement(&ow->ref) <= 0) mxFreeObj(ow);
        }
    }
}
static void mxAddRef(MxObj* o) {
    if (!o) return;
    LONG r = InterlockedIncrement(&o->ref);
    if (o->persistent && r >= 2) mxPinOwner(o);
}
static void mxRelease(MxObj* o) {
    if (!o) return;
    if (o->persistent) {
        LONG r = InterlockedDecrement(&o->ref);
        if (r < 1) InterlockedExchange(&o->ref, 1);
        if (r <= 1) mxUnpinOwner(o);
        return;
    }
    if (InterlockedDecrement(&o->ref) <= 0) mxFreeObj(o);
}

static void mxSetEmpty(VARIANT* r) { if (r) { VariantInit(r); r->vt = VT_EMPTY; } }
static void mxSetNull(VARIANT* r) { if (r) { VariantInit(r); r->vt = VT_NULL; } }
static void mxSetInt(VARIANT* r, int v) { if (r) { VariantInit(r); r->vt = VT_I4; r->lVal = v; } }
static void mxSetBool(VARIANT* r, int v) { if (r) { VariantInit(r); r->vt = VT_BOOL; r->boolVal = v ? VARIANT_TRUE : VARIANT_FALSE; } }
static void mxSetBstr(VARIANT* r, const wchar_t* s) {
    if (!r) return;
    VariantInit(r);
    r->vt = VT_BSTR;
    r->bstrVal = SysAllocString(s ? s : L"");
}
static void mxSetBstrTake(VARIANT* r, BSTR s) {
    if (!r) { if (s) SysFreeString(s); return; }
    VariantInit(r);
    r->vt = VT_BSTR;
    r->bstrVal = s ? s : SysAllocString(L"");
}
static void mxSetObj(VARIANT* r, MxObj* o) {
    if (!r) return;
    VariantInit(r);
    if (!o) { r->vt = VT_DISPATCH; r->pdispVal = NULL; return; }
    mxAddRef(o);
    r->vt = VT_DISPATCH;
    r->pdispVal = (IDispatch*)o;
}

static VARIANT* mxArgAt(DISPPARAMS* dp, int pos) {
    if (!dp || !dp->rgvarg || pos < 0 || pos >= (int)dp->cArgs) return NULL;
    return &dp->rgvarg[dp->cArgs - 1 - pos];
}
static VARIANT* mxPutVal(DISPPARAMS* dp) {
    if (!dp || !dp->rgvarg || dp->cArgs < 1) return NULL;
    return &dp->rgvarg[0];
}
static VARIANT* mxPutArg(DISPPARAMS* dp, int pos) {
    if (!dp || !dp->rgvarg || dp->cArgs < (UINT)(pos + 2)) return NULL;
    return &dp->rgvarg[pos + 1];
}
static int mxArgIsMissing(VARIANT* v) {
    return !v || v->vt == VT_ERROR || v->vt == VT_EMPTY;
}
static const wchar_t* mxArgStr(VARIANT* v, wchar_t** owned) {
    if (owned) *owned = NULL;
    if (!v) return NULL;
    if (v->vt == VT_BSTR && v->bstrVal) return v->bstrVal;
    if (v->vt == VT_BSTR) return L"";
    if (v->vt == VT_NULL || v->vt == VT_EMPTY) return NULL;
    if (v->vt == VT_DISPATCH || v->vt == VT_UNKNOWN) return NULL;
    VARIANT tmp;
    VariantInit(&tmp);
    if (SUCCEEDED(vb6_ComChangeType(&tmp, v, VT_BSTR)) && tmp.vt == VT_BSTR) {
        wchar_t* d = mxDup(tmp.bstrVal ? tmp.bstrVal : L"");
        VariantClear(&tmp);
        if (owned) *owned = d;
        return d;
    }
    VariantClear(&tmp);
    return NULL;
}
static int mxArgLong(VARIANT* v, int def) {
    if (!v) return def;
    if (v->vt == VT_I4) return (int)v->lVal;
    if (v->vt == VT_I2) return (int)v->iVal;
    if (v->vt == VT_UI4) return (int)v->ulVal;
    if (v->vt == VT_BOOL) return v->boolVal ? -1 : 0;
    if (v->vt == VT_R8) return (int)v->dblVal;
    if (v->vt == VT_BSTR) {
        wchar_t* end = NULL;
        long n = wcstol(v->bstrVal ? v->bstrVal : L"", &end, 10);
        return (int)n;
    }
    if (v->vt == VT_NULL || v->vt == VT_EMPTY) return def;
    VARIANT tmp;
    VariantInit(&tmp);
    if (SUCCEEDED(vb6_ComChangeType(&tmp, v, VT_I4))) {
        int r = (int)tmp.lVal;
        VariantClear(&tmp);
        return r;
    }
    VariantClear(&tmp);
    return def;
}
static int mxArgBool(VARIANT* v, int def) {
    if (!v) return def;
    if (v->vt == VT_BOOL) return v->boolVal ? -1 : 0;
    if (v->vt == VT_NULL || v->vt == VT_EMPTY || v->vt == VT_ERROR) return def;
    return mxArgLong(v, def) ? -1 : 0;
}
static void* mxArgObj(VARIANT* v) {
    if (!v) return NULL;
    if (v->vt == VT_DISPATCH && v->pdispVal) return (void*)v->pdispVal;
    if (v->vt == VT_UNKNOWN && v->punkVal) return (void*)v->punkVal;
    return NULL;
}

// b972: shared IDispatch callback invoke helpers (defined with the SAX section)
static int mxSaxInvoke(void* handler, int dispid, const wchar_t* name, int argc, VARIANT* args, VARIANT* out);
static void mxSaxSetHandler(void** slot, void* obj);
static void mxSetExtObj(VARIANT* r, void* o);

// ===========================================================================
// DOM node model
// ===========================================================================

// DOMNodeType values (ai/115 §3.11)
#define MX_N_ELEMENT   1
#define MX_N_ATTR      2
#define MX_N_TEXT      3
#define MX_N_CDATA     4
#define MX_N_ENTITYREF 5
#define MX_N_ENTITY    6
#define MX_N_PI        7
#define MX_N_COMMENT   8
#define MX_N_DOCUMENT  9
#define MX_N_DOCTYPE   10
#define MX_N_FRAGMENT  11
#define MX_N_NOTATION  12

struct MxNode {
    MxObj base;
    int ntype;
    wchar_t* name;        // element tag / attribute name / PI target / doctype name
    wchar_t* value;       // text/comment/cdata/attr value / PI data
    wchar_t* nsuri;       // resolved namespace URI (elements/attrs)
    MxNode** kids;
    int nkids, kcap;
    MxNode** attrs;       // attribute nodes (elements only), each holds an edge ref
    int nattrs, acap;
    MxNode* parent;       // weak
    MxDoc* doc;           // weak (checked against live doc registry)
    MxNode* attrOwner;    // weak (attributes only)
    int specified;
};

// b964: DOMDocument WithEvents 连接点（XMLDOMDocumentEvents {3EFAA427-272F-11D2-836F-0000F87A7782}）
static const IID IID_MxCpc = {0xB196B284, 0xBAB4, 0x101A, {0xB6,0x9C,0x00,0xAA,0x00,0x34,0x1D,0x07}};
static const IID IID_MxCp  = {0xB196B286, 0xBAB4, 0x101A, {0xB6,0x9C,0x00,0xAA,0x00,0x34,0x1D,0x07}};
static const IID IID_MxDocEvents = {0x3EFAA427, 0x272F, 0x11D2, {0x83,0x6F,0x00,0x00,0xF8,0x7A,0x77,0x82}};
#ifndef CONNECT_E_NOCONNECTION
#define CONNECT_E_NOCONNECTION ((HRESULT)0x80040200L)
#endif

typedef struct MxCpc { IConnectionPointContainerVtbl* lpVtbl; MxDoc* owner; } MxCpc;
typedef struct MxCp  { IConnectionPointVtbl* lpVtbl; MxDoc* owner; } MxCp;
static const IConnectionPointContainerVtbl g_mxCpcVtbl;
static const IConnectionPointVtbl g_mxCpVtbl;

struct MxDoc {
    MxNode base;          // ntype = MX_N_DOCUMENT
    int async;
    int validateOnParse;
    int resolveExternals;
    int preserveWhiteSpace;
    int readyState;
    int parsed;
    wchar_t* url;
    wchar_t* selNamespaces;
    wchar_t* selLanguage;
    wchar_t* xmlDecl;     // raw <?xml ...?> text (without trailing CRLF)
    MxObj* parseError;    // persistent
    MxObj* parseErrCol;   // persistent
    MxObj* namespaces;    // schema collection (persistent)
    MxObj* schemas;       // schema collection (persistent)
    MxObj* onreadystatechange;
    MxObj* ondataavailable;
    MxObj* ontransformnode;
    MxObj* implObj;       // persistent

    // b964: WithEvents sink via IConnectionPointContainer（XMLDOMDocumentEvents）
    void*   eventSink;    // IDispatch* of the advised sink
    DWORD   eventCookie;
    DWORD   nextCookie;
    MxCpc   cpc;
    MxCp    cp;
};

// b968: legacy MSXML 1.0 SOM document (Msxml / XMLDocumentClass).  The first
// member is a full MxDoc so the shared node tree / parser / error machinery is
// reused; the extra fields carry the IXMLDocument(2) properties.
typedef struct MxLegDoc {
    MxDoc doc;
    wchar_t* charset;
    wchar_t* mimeType;
    wchar_t* doctypeName;
    wchar_t* dtdURL;
    int legReady;
    int legFileSize;
    wchar_t* modDate;
    wchar_t* updDate;
} MxLegDoc;
static void mxLegDocFreeExtra(MxLegDoc* ld);

// Live document registry: nodes hold a weak MxDoc*; ownerDocument checks this
// list before dereferencing, so a freed doc can never be touched.
#define MX_MAX_LIVE_DOCS 256
static MxDoc* g_liveDocs[MX_MAX_LIVE_DOCS];
static CRITICAL_SECTION* g_mxCs = NULL;
static int g_mxCsInit = 0;

static void mxLock(void) {
    if (!g_mxCsInit) {
        CRITICAL_SECTION* cs = (CRITICAL_SECTION*)malloc(sizeof(CRITICAL_SECTION));
        if (cs) { InitializeCriticalSection(cs); g_mxCs = cs; }
        g_mxCsInit = 1;
    }
    if (g_mxCs) EnterCriticalSection(g_mxCs);
}
static void mxUnlock(void) { if (g_mxCs) LeaveCriticalSection(g_mxCs); }
static void mxRegisterDoc(MxDoc* d) {
    mxLock();
    for (int i = 0; i < MX_MAX_LIVE_DOCS; i++) if (!g_liveDocs[i]) { g_liveDocs[i] = d; break; }
    mxUnlock();
}
static void mxUnregisterDoc(MxDoc* d) {
    mxLock();
    for (int i = 0; i < MX_MAX_LIVE_DOCS; i++) if (g_liveDocs[i] == d) { g_liveDocs[i] = NULL; break; }
    mxUnlock();
}
static int mxDocAlive(MxDoc* d) {
    if (!d) return 0;
    int ok = 0;
    mxLock();
    for (int i = 0; i < MX_MAX_LIVE_DOCS; i++) if (g_liveDocs[i] == d) { ok = 1; break; }
    mxUnlock();
    return ok;
}

static MxNode* mxNewNode(int ntype) {
    MxNode* n = (MxNode*)calloc(1, sizeof(MxNode));
    if (!n) return NULL;
    n->base.lpVtbl = &g_mxVtbl;
    n->base.ref = 1;
    n->base.kind = (ntype == MX_N_DOCUMENT) ? MX_K_DOC : MX_K_NODE;
    n->ntype = ntype;
    n->specified = 1;
    return n;
}
static MxDoc* mxNewDoc(void) {
    MxDoc* d = (MxDoc*)calloc(1, sizeof(MxDoc));
    if (!d) return NULL;
    d->base.base.lpVtbl = &g_mxVtbl;
    d->base.base.ref = 1;
    d->base.base.kind = MX_K_DOC;
    d->base.ntype = MX_N_DOCUMENT;
    d->base.doc = d;
    d->base.specified = 1;
    d->preserveWhiteSpace = 0;   /* MSXML default is False (measured against real msxml6) */
    d->validateOnParse = 1;
    d->resolveExternals = 0;
    d->selLanguage = mxDup(L"XPath");
    d->cpc.lpVtbl = &g_mxCpcVtbl; d->cpc.owner = d;
    d->cp.lpVtbl = &g_mxCpVtbl;   d->cp.owner = d;
    mxRegisterDoc(d);
    return d;
}
static void mxNodeClearDocPtrs(MxNode* n, MxDoc* d) {
    if (!n) return;
    if (n->doc == d) n->doc = NULL;
    for (int i = 0; i < n->nkids; i++) mxNodeClearDocPtrs(n->kids[i], d);
    for (int i = 0; i < n->nattrs; i++) mxNodeClearDocPtrs(n->attrs[i], d);
}
static void mxFreeNode(MxNode* n);
static void mxFreeObj(MxObj* o) {
    if (!o) return;
    /* b968: all native MSXML objects share one IDispatch vtable (g_mxVtbl), so the
     * RTL dispid cache key (obj, vtbl, name) cannot tell two kinds apart after an
     * address is reused: a freed NsPrefix/NodeList entry (item=0) was hit by a new
     * legacy collection (item=65539) on CI x64 -> Invoke(0) -> 438.  Drop our cache
     * entries before the memory goes back to the allocator. */
    vb6_DispidCacheDropObject(o);
    if (o->kind == MX_K_DOC || o->kind == MX_K_LEGDOC) {
        MxDoc* d = (MxDoc*)o;
        if (o->kind == MX_K_LEGDOC) mxLegDocFreeExtra((MxLegDoc*)o);
        mxNodeClearDocPtrs((MxNode*)d, d);
        mxUnregisterDoc(d);
        mxFreeNode((MxNode*)d);
        return;
    }
    if (o->kind == MX_K_NODE || o->kind == MX_K_LEGELEM) {
        mxFreeNode((MxNode*)o);
        return;
    }
    // Other kinds freed by their own helpers declared later.
    extern void mxFreeOtherObj(MxObj* o);
    mxFreeOtherObj(o);
}
static void mxFreeNode(MxNode* n) {
    if (!n) return;
    for (int i = 0; i < n->nkids; i++) {
        MxNode* k = n->kids[i];
        if (k) { k->parent = NULL; mxRelease((MxObj*)k); }
    }
    for (int i = 0; i < n->nattrs; i++) {
        MxNode* a = n->attrs[i];
        if (a) { a->attrOwner = NULL; mxRelease((MxObj*)a); }
    }
    free(n->kids);
    free(n->attrs);
    free(n->name);
    free(n->value);
    free(n->nsuri);
    if (n->ntype == MX_N_DOCUMENT) {
        MxDoc* d = (MxDoc*)n;
        if (d->parseError) { MxObj* x = d->parseError; d->parseError = NULL; x->persistent = 0; x->ref = 0; mxFreeObj(x); }
        if (d->parseErrCol) { MxObj* x = d->parseErrCol; d->parseErrCol = NULL; x->persistent = 0; x->ref = 0; mxFreeObj(x); }
        if (d->namespaces) { MxObj* x = d->namespaces; d->namespaces = NULL; x->persistent = 0; x->ref = 0; mxFreeObj(x); }
        if (d->schemas) { MxObj* x = d->schemas; d->schemas = NULL; x->persistent = 0; x->ref = 0; mxFreeObj(x); }
        if (d->implObj) { MxObj* x = d->implObj; d->implObj = NULL; x->persistent = 0; x->ref = 0; mxFreeObj(x); }
        if (d->onreadystatechange) { MxObj* x = d->onreadystatechange; d->onreadystatechange = NULL; x->persistent = 0; x->ref = 0; mxFreeObj(x); }
        if (d->ondataavailable) { MxObj* x = d->ondataavailable; d->ondataavailable = NULL; x->persistent = 0; x->ref = 0; mxFreeObj(x); }
        if (d->ontransformnode) { MxObj* x = d->ontransformnode; d->ontransformnode = NULL; x->persistent = 0; x->ref = 0; mxFreeObj(x); }
        if (d->eventSink) { IUnknown* u = (IUnknown*)d->eventSink; d->eventSink = NULL; d->eventCookie = 0; u->lpVtbl->Release(u); }
        free(d->url);
        free(d->selNamespaces);
        free(d->selLanguage);
        free(d->xmlDecl);
    }
    free(n);
}

// --- tree helpers ---

static MxDoc* mxDocOfNode(MxNode* n) {
    if (!n) return NULL;
    if (n->ntype == MX_N_DOCUMENT) return (MxDoc*)n;
    if (mxDocAlive(n->doc)) return n->doc;
    return NULL;
}

static void mxNodeSetDoc(MxNode* n, MxDoc* d) {
    if (!n) return;
    n->doc = d;
    for (int i = 0; i < n->nkids; i++) mxNodeSetDoc(n->kids[i], d);
    for (int i = 0; i < n->nattrs; i++) mxNodeSetDoc(n->attrs[i], d);
}

static int mxNodeIndexOf(MxNode* parent, MxNode* child) {
    if (!parent || !child) return -1;
    for (int i = 0; i < parent->nkids; i++) if (parent->kids[i] == child) return i;
    return -1;
}

// Detach a child from its parent: removes the edge and drops the edge ref.
// Caller must hold its own reference if it still wants the node.
static void mxNodeDetach(MxNode* n) {
    if (!n || !n->parent) return;
    MxNode* p = n->parent;
    int idx = mxNodeIndexOf(p, n);
    if (idx >= 0) {
        memmove(&p->kids[idx], &p->kids[idx + 1], (size_t)(p->nkids - idx - 1) * sizeof(MxNode*));
        p->nkids--;
        n->parent = NULL;
        mxRelease((MxObj*)n);
    }
}

static int mxNodeInsert(MxNode* parent, MxNode* child, int pos) {
    if (!parent || !child) return 0;
    if (pos < 0 || pos > parent->nkids) pos = parent->nkids;
    // detach from old parent (drops old edge ref; we keep ours via caller ref)
    if (child->parent) mxNodeDetach(child);
    if (parent->nkids >= parent->kcap) {
        int nc = parent->kcap ? parent->kcap * 2 : 4;
        MxNode** nk = (MxNode**)realloc(parent->kids, (size_t)nc * sizeof(MxNode*));
        if (!nk) return 0;
        parent->kids = nk;
        parent->kcap = nc;
    }
    if (pos < parent->nkids)
        memmove(&parent->kids[pos + 1], &parent->kids[pos], (size_t)(parent->nkids - pos) * sizeof(MxNode*));
    parent->kids[pos] = child;
    parent->nkids++;
    child->parent = parent;
    mxAddRef((MxObj*)child);   // edge ref
    MxDoc* d = mxDocOfNode(parent);
    mxNodeSetDoc(child, d);
    return 1;
}

static int mxNodeAppend(MxNode* parent, MxNode* child) {
    return mxNodeInsert(parent, child, parent ? parent->nkids : 0);
}

static void mxNodeSetName(MxNode* n, const wchar_t* name) {
    if (!n) return;
    free(n->name);
    n->name = mxDup(name ? name : L"");
}
static void mxNodeSetValue(MxNode* n, const wchar_t* value) {
    if (!n) return;
    free(n->value);
    n->value = mxDup(value ? value : L"");
}

static MxNode* mxNodeNewStr(int ntype, const wchar_t* name, const wchar_t* value) {
    MxNode* n = mxNewNode(ntype);
    if (!n) return NULL;
    if (name) n->name = mxDup(name);
    if (value) n->value = mxDup(value);
    return n;
}

// Attribute helpers (attributes are MxNode with ntype=MX_N_ATTR)
static MxNode* mxAttrFind(MxNode* elem, const wchar_t* name) {
    if (!elem || !name) return NULL;
    for (int i = 0; i < elem->nattrs; i++) {
        MxNode* a = elem->attrs[i];
        if (a && mxEq(a->name, name)) return a;
    }
    return NULL;
}
static MxNode* mxAttrSet(MxNode* elem, const wchar_t* name, const wchar_t* value, int* created) {
    if (created) *created = 0;
    if (!elem || !name) return NULL;
    MxNode* a = mxAttrFind(elem, name);
    if (a) {
        mxNodeSetValue(a, value ? value : L"");
        return a;
    }
    a = mxNewNode(MX_N_ATTR);
    if (!a) return NULL;
    a->name = mxDup(name);
    a->value = mxDup(value ? value : L"");
    a->specified = 1;
    a->doc = elem->doc;
    a->attrOwner = elem;
    if (elem->nattrs >= elem->acap) {
        int nc = elem->acap ? elem->acap * 2 : 4;
        MxNode** na = (MxNode**)realloc(elem->attrs, (size_t)nc * sizeof(MxNode*));
        if (!na) { mxRelease((MxObj*)a); return NULL; }
        elem->attrs = na;
        elem->acap = nc;
    }
    elem->attrs[elem->nattrs++] = a;
    if (created) *created = 1;
    return a;
}
static int mxAttrRemove(MxNode* elem, const wchar_t* name) {
    if (!elem || !name) return 0;
    for (int i = 0; i < elem->nattrs; i++) {
        MxNode* a = elem->attrs[i];
        if (a && mxEq(a->name, name)) {
            memmove(&elem->attrs[i], &elem->attrs[i + 1], (size_t)(elem->nattrs - i - 1) * sizeof(MxNode*));
            elem->nattrs--;
            a->attrOwner = NULL;
            mxRelease((MxObj*)a);
            return 1;
        }
    }
    return 0;
}

// Namespace helpers: resolve prefix via xmlns:* attributes on ancestors
static const wchar_t* mxLookupNsPrefix(MxNode* n, const wchar_t* prefix) {
    if (!prefix) return NULL;
    for (MxNode* cur = n; cur; cur = cur->parent) {
        if (cur->ntype != MX_N_ELEMENT) continue;
        for (int i = 0; i < cur->nattrs; i++) {
            MxNode* a = cur->attrs[i];
            if (!a || !a->name) continue;
            if (_wcsnicmp(a->name, L"xmlns:", 6) == 0 && _wcsicmp(a->name + 6, prefix) == 0)
                return a->value ? a->value : L"";
        }
    }
    if (_wcsicmp(prefix, L"xml") == 0) return L"http://www.w3.org/XML/1998/namespace";
    return NULL;
}
static const wchar_t* mxLookupNsDefault(MxNode* n) {
    for (MxNode* cur = n; cur; cur = cur->parent) {
        if (cur->ntype != MX_N_ELEMENT) continue;
        for (int i = 0; i < cur->nattrs; i++) {
            MxNode* a = cur->attrs[i];
            if (a && a->name && _wcsicmp(a->name, L"xmlns") == 0) return a->value ? a->value : L"";
        }
    }
    return NULL;
}
static const wchar_t* mxLocalName(const wchar_t* qname) {
    if (!qname) return L"";
    const wchar_t* c = wcschr(qname, L':');
    return c ? c + 1 : qname;
}
static void mxNodeResolveNs(MxNode* n) {
    if (!n) return;
    if (n->ntype == MX_N_ELEMENT && n->name) {
        const wchar_t* c = wcschr(n->name, L':');
        if (c) {
            wchar_t* pre = mxDupN(n->name, (int)(c - n->name));
            const wchar_t* uri = mxLookupNsPrefix(n, pre);
            free(n->nsuri);
            n->nsuri = mxDup(uri ? uri : L"");
            free(pre);
        } else {
            const wchar_t* uri = mxLookupNsDefault(n);
            free(n->nsuri);
            n->nsuri = mxDup(uri ? uri : L"");
        }
        for (int i = 0; i < n->nattrs; i++) mxNodeResolveNs(n->attrs[i]);
    } else if (n->ntype == MX_N_ATTR && n->name) {
        const wchar_t* c = wcschr(n->name, L':');
        if (c) {
            wchar_t* pre = mxDupN(n->name, (int)(c - n->name));
            const wchar_t* uri = mxLookupNsPrefix(n->attrOwner ? n->attrOwner : NULL, pre);
            free(n->nsuri);
            n->nsuri = mxDup(uri ? uri : L"");
            free(pre);
        }
    }
    for (int i = 0; i < n->nkids; i++) mxNodeResolveNs(n->kids[i]);
}

// Text value of a node (concatenated descendant text for elements/doc/fragment)
static void mxTextCollect(MxNode* n, MxBuf* b) {
    if (!n) return;
    if (n->ntype == MX_N_TEXT || n->ntype == MX_N_CDATA) {
        if (n->value) mxBufPut(b, n->value);
        return;
    }
    if (n->ntype == MX_N_ATTR || n->ntype == MX_N_COMMENT || n->ntype == MX_N_PI) {
        if (n->value) mxBufPut(b, n->value);
        return;
    }
    for (int i = 0; i < n->nkids; i++) mxTextCollect(n->kids[i], b);
}
static wchar_t* mxNodeTextAlloc(MxNode* n) {
    MxBuf b; mxBufInit(&b);
    mxTextCollect(n, &b);
    if (!b.p) return mxDup(L"");
    return b.p;
}

// --- serializer ---

static void mxEscapeText(MxBuf* b, const wchar_t* s, int attr) {
    if (!s) return;
    for (const wchar_t* p = s; *p; p++) {
        switch (*p) {
        case L'&': mxBufPut(b, L"&amp;"); break;
        case L'<': mxBufPut(b, L"&lt;"); break;
        case L'>': mxBufPut(b, L"&gt;"); break;
        case L'"': if (attr) mxBufPut(b, L"&quot;"); else mxBufPutC(b, L'"'); break;
        default: mxBufPutC(b, *p); break;
        }
    }
}

static void mxSerialize(MxNode* n, MxBuf* b) {
    if (!n) return;
    switch (n->ntype) {
    case MX_N_DOCUMENT: {
        MxDoc* d = (MxDoc*)n;
        if (d->xmlDecl && d->xmlDecl[0]) { mxBufPut(b, d->xmlDecl); mxBufPut(b, L"\r\n"); }
        for (int i = 0; i < n->nkids; i++) mxSerialize(n->kids[i], b);
        break;
    }
    case MX_N_ELEMENT: {
        mxBufPutC(b, L'<');
        mxBufPut(b, n->name ? n->name : L"");
        for (int i = 0; i < n->nattrs; i++) {
            MxNode* a = n->attrs[i];
            if (!a) continue;
            mxBufPutC(b, L' ');
            mxBufPut(b, a->name ? a->name : L"");
            mxBufPut(b, L"=\"");
            mxEscapeText(b, a->value ? a->value : L"", 1);
            mxBufPutC(b, L'"');
        }
        if (n->nkids == 0) {
            mxBufPut(b, L"/>");
        } else {
            mxBufPutC(b, L'>');
            for (int i = 0; i < n->nkids; i++) mxSerialize(n->kids[i], b);
            mxBufPut(b, L"</");
            mxBufPut(b, n->name ? n->name : L"");
            mxBufPutC(b, L'>');
        }
        break;
    }
    case MX_N_TEXT:
        mxEscapeText(b, n->value ? n->value : L"", 0);
        break;
    case MX_N_CDATA:
        mxBufPut(b, L"<![CDATA[");
        mxBufPut(b, n->value ? n->value : L"");
        mxBufPut(b, L"]]>");
        break;
    case MX_N_COMMENT:
        mxBufPut(b, L"<!--");
        mxBufPut(b, n->value ? n->value : L"");
        mxBufPut(b, L"-->");
        break;
    case MX_N_PI:
        mxBufPut(b, L"<?");
        mxBufPut(b, n->name ? n->name : L"");
        if (n->value && n->value[0]) { mxBufPutC(b, L' '); mxBufPut(b, n->value); }
        mxBufPut(b, L"?>");
        break;
    case MX_N_DOCTYPE:
        mxBufPut(b, L"<!DOCTYPE ");
        mxBufPut(b, n->name ? n->name : L"");
        if (n->value && n->value[0]) { mxBufPutC(b, L' '); mxBufPut(b, n->value); }
        mxBufPutC(b, L'>');
        break;
    case MX_N_ENTITYREF:
        mxBufPutC(b, L'&');
        mxBufPut(b, n->name ? n->name : L"");
        mxBufPutC(b, L';');
        break;
    case MX_N_ATTR:
        mxEscapeText(b, n->value ? n->value : L"", 1);
        break;
    case MX_N_FRAGMENT:
        for (int i = 0; i < n->nkids; i++) mxSerialize(n->kids[i], b);
        break;
    default:
        break;
    }
}

static wchar_t* mxSerializeAlloc(MxNode* n) {
    MxBuf b; mxBufInit(&b);
    mxSerialize(n, &b);
    return b.p ? b.p : mxDup(L"");
}

static const wchar_t* mxNodeTypeString(int t) {
    switch (t) {
    case MX_N_ELEMENT:   return L"element";
    case MX_N_ATTR:      return L"attribute";
    case MX_N_TEXT:      return L"text";
    case MX_N_CDATA:     return L"cdatasection";
    case MX_N_ENTITYREF: return L"entityreference";
    case MX_N_ENTITY:    return L"entity";
    case MX_N_PI:        return L"processinginstruction";
    case MX_N_COMMENT:   return L"comment";
    case MX_N_DOCUMENT:  return L"document";
    case MX_N_DOCTYPE:   return L"documenttype";
    case MX_N_FRAGMENT:  return L"documentfragment";
    case MX_N_NOTATION:  return L"notation";
    default:             return L"unknown";
    }
}
static const wchar_t* mxNodeNameOf(MxNode* n) {
    if (!n) return L"";
    switch (n->ntype) {
    case MX_N_ELEMENT:   return n->name ? n->name : L"";
    case MX_N_ATTR:      return n->name ? n->name : L"";
    case MX_N_PI:        return n->name ? n->name : L"";
    case MX_N_DOCTYPE:   return n->name ? n->name : L"";
    case MX_N_TEXT:      return L"#text";
    case MX_N_CDATA:     return L"#cdata-section";
    case MX_N_COMMENT:   return L"#comment";
    case MX_N_DOCUMENT:  return L"#document";
    case MX_N_FRAGMENT:  return L"#document-fragment";
    default:             return n->name ? n->name : L"";
    }
}

// ===========================================================================
// XML parser
// ===========================================================================

typedef struct MxParser {
    const wchar_t* s;
    int len;
    int pos;
    MxDoc* doc;
    int error;
    int errPos;
    int errLine;
    int errCol;
    wchar_t errReason[256];
    int stripWs;
} MxParser;

static void mxDocClearChildren(MxDoc* d) {
    if (!d) return;
    MxNode* n = (MxNode*)d;
    for (int i = 0; i < n->nkids; i++) {
        MxNode* k = n->kids[i];
        if (k) { k->parent = NULL; mxRelease((MxObj*)k); }
    }
    n->nkids = 0;
}

static void mxParseErrorAt(MxParser* p, const wchar_t* reason) {
    if (p->error) return;
    p->error = 1;
    p->errPos = p->pos;
    int line = 1, col = 1;
    int lim = p->pos < p->len ? p->pos : p->len;
    for (int i = 0; i < lim; i++) {
        if (p->s[i] == L'\n') { line++; col = 1; }
        else col++;
    }
    p->errLine = line;
    p->errCol = col;
    wcsncpy(p->errReason, reason ? reason : L"syntax error", 255);
    p->errReason[255] = 0;
}

static int mxIsNameStart(wchar_t c) {
    return (c >= L'A' && c <= L'Z') || (c >= L'a' && c <= L'z') || c == L'_' || c == L':' || c > 127;
}
static int mxIsNameChar(wchar_t c) {
    return mxIsNameStart(c) || (c >= L'0' && c <= L'9') || c == L'-' || c == L'.';
}
static int mxIsWs(wchar_t c) { return c == L' ' || c == L'\t' || c == L'\r' || c == L'\n'; }

static void mxSkipWs(MxParser* p) {
    while (p->pos < p->len && mxIsWs(p->s[p->pos])) p->pos++;
}

static int mxParseName(MxParser* p, MxBuf* out) {
    if (p->pos >= p->len || !mxIsNameStart(p->s[p->pos])) return 0;
    int start = p->pos;
    p->pos++;
    while (p->pos < p->len && mxIsNameChar(p->s[p->pos])) p->pos++;
    mxBufPutN(out, p->s + start, p->pos - start);
    return 1;
}

static void mxDecodeEntities(MxParser* p, const wchar_t* s, int n, MxBuf* out) {
    for (int i = 0; i < n; i++) {
        wchar_t c = s[i];
        if (c != L'&') { mxBufPutC(out, c); continue; }
        int semi = -1;
        for (int j = i + 1; j < n && j < i + 16; j++) {
            if (s[j] == L';') { semi = j; break; }
            if (s[j] == L'&' || s[j] == L' ' || s[j] == L'<' || s[j] == L'\n') break;
        }
        if (semi < 0) { mxBufPutC(out, c); continue; }
        int elen = semi - i - 1;
        const wchar_t* ent = s + i + 1;
        if (elen == 3 && wcsncmp(ent, L"amp", 3) == 0) mxBufPutC(out, L'&');
        else if (elen == 2 && wcsncmp(ent, L"lt", 2) == 0) mxBufPutC(out, L'<');
        else if (elen == 2 && wcsncmp(ent, L"gt", 2) == 0) mxBufPutC(out, L'>');
        else if (elen == 4 && wcsncmp(ent, L"quot", 4) == 0) mxBufPutC(out, L'"');
        else if (elen == 4 && wcsncmp(ent, L"apos", 4) == 0) mxBufPutC(out, L'\'');
        else if (elen >= 2 && ent[0] == L'#') {
            unsigned long cp = 0;
            if (ent[1] == L'x' || ent[1] == L'X') {
                for (int k = 2; k < elen; k++) {
                    wchar_t d = ent[k];
                    if (d >= L'0' && d <= L'9') cp = cp * 16 + (unsigned long)(d - L'0');
                    else if (d >= L'a' && d <= L'f') cp = cp * 16 + (unsigned long)(d - L'a' + 10);
                    else if (d >= L'A' && d <= L'F') cp = cp * 16 + (unsigned long)(d - L'A' + 10);
                    else break;
                }
            } else {
                for (int k = 1; k < elen; k++) {
                    if (ent[k] >= L'0' && ent[k] <= L'9') cp = cp * 10 + (unsigned long)(ent[k] - L'0');
                    else break;
                }
            }
            if (cp && cp <= 0x10FFFF) {
                if (cp <= 0xFFFF) mxBufPutC(out, (wchar_t)cp);
                else {
                    cp -= 0x10000;
                    mxBufPutC(out, (wchar_t)(0xD800 + (cp >> 10)));
                    mxBufPutC(out, (wchar_t)(0xDC00 + (cp & 0x3FF)));
                }
            }
        } else {
            mxBufPutN(out, s + i, semi - i + 1);   // unknown entity: keep literal
        }
        i = semi;
    }
}

static MxNode* mxParseElement(MxParser* p);

// Parse comments / PIs / whitespace between elements. Returns 1 if something parsed.
static int mxParseMisc(MxParser* p, MxNode* parent) {
    int any = 0;
    for (;;) {
        mxSkipWs(p);
        if (p->pos + 3 < p->len && wcsncmp(p->s + p->pos, L"<!--", 4) == 0) {
            int start = p->pos + 4;
            const wchar_t* endp = wcsstr(p->s + start, L"-->");
            if (!endp) { mxParseErrorAt(p, L"Unterminated comment"); return any; }
            int end = (int)(endp - p->s);
            MxNode* c = mxNodeNewStr(MX_N_COMMENT, NULL, NULL);
            c->value = mxDupN(p->s + start, end - start);
            c->doc = p->doc;
            mxNodeAppend(parent, c);
            mxRelease((MxObj*)c);
            p->pos = end + 3;
            any = 1;
            continue;
        }
        if (p->pos + 2 < p->len && wcsncmp(p->s + p->pos, L"<?", 2) == 0) {
            int start = p->pos + 2;
            const wchar_t* endp = wcsstr(p->s + start, L"?>");
            if (!endp) { mxParseErrorAt(p, L"Unterminated processing instruction"); return any; }
            int end = (int)(endp - p->s);
            MxBuf nm, dt; mxBufInit(&nm); mxBufInit(&dt);
            int q = start;
            while (q < end && !mxIsWs(p->s[q])) { mxBufPutC(&nm, p->s[q]); q++; }
            while (q < end && mxIsWs(p->s[q])) q++;
            if (q < end) mxBufPutN(&dt, p->s + q, end - q);
            MxNode* pi = mxNodeNewStr(MX_N_PI, nm.p ? nm.p : L"", dt.p ? dt.p : L"");
            pi->doc = p->doc;
            mxNodeAppend(parent, pi);
            mxRelease((MxObj*)pi);
            mxBufFree(&nm); mxBufFree(&dt);
            p->pos = end + 2;
            any = 1;
            continue;
        }
        break;
    }
    return any;
}

static void mxParseDoctype(MxParser* p, MxNode* parent) {
    int start = p->pos;   // at "<!DOCTYPE"
    p->pos += 9;
    mxSkipWs(p);
    MxBuf nm; mxBufInit(&nm);
    if (!mxParseName(p, &nm)) { mxBufFree(&nm); mxParseErrorAt(p, L"Invalid DOCTYPE"); return; }
    int restStart = p->pos;
    int depth = 0;
    int inQuote = 0;
    wchar_t qc = 0;
    while (p->pos < p->len) {
        wchar_t c = p->s[p->pos];
        if (inQuote) {
            if (c == qc) inQuote = 0;
        } else if (c == L'"' || c == L'\'') {
            inQuote = 1; qc = c;
        } else if (c == L'[') {
            depth++;
        } else if (c == L']') {
            if (depth > 0) depth--;
        } else if (c == L'>' && depth == 0) {
            break;
        }
        p->pos++;
    }
    int restEnd = p->pos;
    if (p->pos < p->len && p->s[p->pos] == L'>') p->pos++;
    else mxParseErrorAt(p, L"Unterminated DOCTYPE");
    MxNode* dt = mxNodeNewStr(MX_N_DOCTYPE, nm.p ? nm.p : L"", NULL);
    if (restEnd > restStart) {
        // trim trailing whitespace of the internal subset / ids
        int e = restEnd;
        while (e > restStart && mxIsWs(p->s[e - 1])) e--;
        if (e > restStart) dt->value = mxDupN(p->s + restStart, e - restStart);
    }
    dt->doc = p->doc;
    mxNodeAppend(parent, dt);
    mxRelease((MxObj*)dt);
    mxBufFree(&nm);
    (void)start;
}

static MxNode* mxParseElement(MxParser* p) {
    if (p->pos >= p->len || p->s[p->pos] != L'<') return NULL;
    p->pos++;
    MxBuf nm; mxBufInit(&nm);
    if (!mxParseName(p, &nm)) { mxBufFree(&nm); mxParseErrorAt(p, L"Invalid element name"); return NULL; }
    MxNode* el = mxNodeNewStr(MX_N_ELEMENT, nm.p ? nm.p : L"", NULL);
    mxBufFree(&nm);
    if (!el) { mxParseErrorAt(p, L"Out of memory"); return NULL; }
    el->doc = p->doc;

    // attributes
    for (;;) {
        mxSkipWs(p);
        if (p->pos >= p->len) { mxParseErrorAt(p, L"Unexpected end of input in tag"); mxRelease((MxObj*)el); return NULL; }
        if (p->s[p->pos] == L'>' || p->s[p->pos] == L'/') break;
        MxBuf an; mxBufInit(&an);
        if (!mxParseName(p, &an)) { mxBufFree(&an); mxParseErrorAt(p, L"Invalid attribute name"); mxRelease((MxObj*)el); return NULL; }
        mxSkipWs(p);
        if (p->pos >= p->len || p->s[p->pos] != L'=') {
            mxBufFree(&an); mxParseErrorAt(p, L"Expected '=' after attribute name"); mxRelease((MxObj*)el); return NULL;
        }
        p->pos++;
        mxSkipWs(p);
        if (p->pos >= p->len || (p->s[p->pos] != L'"' && p->s[p->pos] != L'\'')) {
            mxBufFree(&an); mxParseErrorAt(p, L"Attribute value must be quoted"); mxRelease((MxObj*)el); return NULL;
        }
        wchar_t q = p->s[p->pos++];
        int vstart = p->pos;
        while (p->pos < p->len && p->s[p->pos] != q) p->pos++;
        if (p->pos >= p->len) {
            mxBufFree(&an); mxParseErrorAt(p, L"Unterminated attribute value"); mxRelease((MxObj*)el); return NULL;
        }
        MxBuf dv; mxBufInit(&dv);
        mxDecodeEntities(p, p->s + vstart, p->pos - vstart, &dv);
        p->pos++;
        mxAttrSet(el, an.p ? an.p : L"", dv.p ? dv.p : L"", NULL);
        mxBufFree(&an); mxBufFree(&dv);
    }

    // resolve element/attr namespace (parent already resolved)
    mxNodeResolveNs(el);

    if (p->pos < p->len && p->s[p->pos] == L'/') {
        p->pos++;
        if (p->pos < p->len && p->s[p->pos] == L'>') p->pos++;
        else { mxParseErrorAt(p, L"Expected '>' after '/'"); mxRelease((MxObj*)el); return NULL; }
        return el;
    }
    if (p->pos >= p->len || p->s[p->pos] != L'>') {
        mxParseErrorAt(p, L"Expected '>' to close start tag");
        mxRelease((MxObj*)el);
        return NULL;
    }
    p->pos++;

    // content
    while (p->pos < p->len) {
        wchar_t c = p->s[p->pos];
        if (c == L'<') {
            if (p->pos + 1 < p->len && p->s[p->pos + 1] == L'/') {
                p->pos += 2;
                MxBuf en; mxBufInit(&en);
                if (!mxParseName(p, &en)) { mxBufFree(&en); mxParseErrorAt(p, L"Invalid end tag name"); mxRelease((MxObj*)el); return NULL; }
                mxSkipWs(p);
                if (p->pos >= p->len || p->s[p->pos] != L'>') {
                    mxBufFree(&en); mxParseErrorAt(p, L"Expected '>' in end tag"); mxRelease((MxObj*)el); return NULL;
                }
                p->pos++;
                int match = (en.p && el->name && wcscmp(en.p, el->name) == 0);
                if (!match) {
                    wchar_t rb[256];
                    _snwprintf(rb, 255, L"End tag '%ls' does not match start tag '%ls'", en.p ? en.p : L"", el->name ? el->name : L"");
                    rb[255] = 0;
                    mxBufFree(&en);
                    mxParseErrorAt(p, rb);
                    mxRelease((MxObj*)el);
                    return NULL;
                }
                mxBufFree(&en);
                return el;
            }
            if (p->pos + 8 < p->len && wcsncmp(p->s + p->pos, L"<![CDATA[", 9) == 0) {
                int start = p->pos + 9;
                const wchar_t* endp = wcsstr(p->s + start, L"]]>");
                if (!endp) { mxParseErrorAt(p, L"Unterminated CDATA section"); mxRelease((MxObj*)el); return NULL; }
                int end = (int)(endp - p->s);
                MxNode* cd = mxNodeNewStr(MX_N_CDATA, NULL, NULL);
                cd->value = mxDupN(p->s + start, end - start);
                cd->doc = p->doc;
                mxNodeAppend(el, cd);
                mxRelease((MxObj*)cd);
                p->pos = end + 3;
                continue;
            }
            if (p->pos + 3 < p->len && wcsncmp(p->s + p->pos, L"<!--", 4) == 0) {
                int start = p->pos + 4;
                const wchar_t* endp = wcsstr(p->s + start, L"-->");
                if (!endp) { mxParseErrorAt(p, L"Unterminated comment"); mxRelease((MxObj*)el); return NULL; }
                int end = (int)(endp - p->s);
                MxNode* cm = mxNodeNewStr(MX_N_COMMENT, NULL, NULL);
                cm->value = mxDupN(p->s + start, end - start);
                cm->doc = p->doc;
                mxNodeAppend(el, cm);
                mxRelease((MxObj*)cm);
                p->pos = end + 3;
                continue;
            }
            if (p->pos + 1 < p->len && p->s[p->pos + 1] == L'?') {
                int start = p->pos + 2;
                const wchar_t* endp = wcsstr(p->s + start, L"?>");
                if (!endp) { mxParseErrorAt(p, L"Unterminated processing instruction"); mxRelease((MxObj*)el); return NULL; }
                int end = (int)(endp - p->s);
                MxBuf pn, pd; mxBufInit(&pn); mxBufInit(&pd);
                int q = start;
                while (q < end && !mxIsWs(p->s[q])) { mxBufPutC(&pn, p->s[q]); q++; }
                while (q < end && mxIsWs(p->s[q])) q++;
                if (q < end) mxBufPutN(&pd, p->s + q, end - q);
                MxNode* pi = mxNodeNewStr(MX_N_PI, pn.p ? pn.p : L"", pd.p ? pd.p : L"");
                pi->doc = p->doc;
                mxNodeAppend(el, pi);
                mxRelease((MxObj*)pi);
                mxBufFree(&pn); mxBufFree(&pd);
                p->pos = end + 2;
                continue;
            }
            if (p->pos + 1 < p->len && p->s[p->pos + 1] == L'!') {
                mxParseErrorAt(p, L"Unexpected markup declaration");
                mxRelease((MxObj*)el);
                return NULL;
            }
            MxNode* child = mxParseElement(p);
            if (!child) { mxRelease((MxObj*)el); return NULL; }
            mxNodeAppend(el, child);
            mxRelease((MxObj*)child);
            if (p->error) { mxRelease((MxObj*)el); return NULL; }
            continue;
        }
        // text
        int start = p->pos;
        while (p->pos < p->len && p->s[p->pos] != L'<') p->pos++;
        MxBuf tv; mxBufInit(&tv);
        mxDecodeEntities(p, p->s + start, p->pos - start, &tv);
        if (tv.len > 0) {
            int wsOnly = 1;
            for (int i = 0; i < tv.len; i++) if (!mxIsWs(tv.p[i])) { wsOnly = 0; break; }
            if (!(p->stripWs && wsOnly)) {
                MxNode* tx = mxNodeNewStr(MX_N_TEXT, NULL, tv.p);
                tx->doc = p->doc;
                mxNodeAppend(el, tx);
                mxRelease((MxObj*)tx);
            }
        }
        mxBufFree(&tv);
    }
    mxParseErrorAt(p, L"Unexpected end of input");
    mxRelease((MxObj*)el);
    return NULL;
}

// b964: DOMDocument WithEvents 事件（XMLDOMDocumentEvents）
//   ondataavailable     = 198
//   onreadystatechange  = -609
static void mxDocFireEvent(MxDoc* d, DISPID dispid) {
    if (!d || !d->eventSink) return;
    IDispatch* sink = (IDispatch*)d->eventSink;
    DISPPARAMS dp;
    memset(&dp, 0, sizeof(dp));
    VARIANT res;
    VariantInit(&res);
    sink->lpVtbl->Invoke(sink, dispid, &IID_NULL, LOCALE_USER_DEFAULT,
                         DISPATCH_METHOD, &dp, &res, NULL, NULL);
    VariantClear(&res);
}
static void mxDocSetReady(MxDoc* d, int rs) {
    if (!d) return;
    int changed = (d->readyState != rs);
    d->readyState = rs;
    if (changed && d->async) mxDocFireEvent(d, (DISPID)-609);
}

static int mxDocValidateSchema(MxDoc* d);   // b971 (defined with the schema object model)
static int mxParseIntoDoc(MxDoc* d, const wchar_t* text) {
    MxParser p;
    memset(&p, 0, sizeof(p));
    p.s = text ? text : L"";
    p.len = (int)wcslen(p.s);
    p.pos = 0;
    p.doc = d;
    p.stripWs = d->preserveWhiteSpace ? 0 : 1;
    if (p.len > 0 && p.s[0] == 0xFEFF) p.pos = 1;

    mxDocClearChildren(d);
    free(d->xmlDecl); d->xmlDecl = NULL;
    d->parsed = 0;
    d->base.doc = d;
    if (d->async) mxDocSetReady(d, 1);

    // prolog: XML declaration + misc
    if (p.pos + 5 < p.len && wcsncmp(p.s + p.pos, L"<?xml", 5) == 0 &&
        (p.pos + 5 < p.len && (mxIsWs(p.s[p.pos + 5]) || p.s[p.pos + 5] == L'?'))) {
        const wchar_t* endp = wcsstr(p.s + p.pos + 5, L"?>");
        if (!endp) { mxParseErrorAt(&p, L"Unterminated XML declaration"); }
        else {
            int end = (int)(endp - p.s);
            d->xmlDecl = mxDupN(p.s + p.pos, end + 2 - p.pos);
            p.pos = end + 2;
        }
    }
    if (!p.error) {
        mxParseMisc(&p, (MxNode*)d);
        mxSkipWs(&p);
        if (p.pos + 9 < p.len && wcsncmp(p.s + p.pos, L"<!DOCTYPE", 9) == 0) {
            mxParseDoctype(&p, (MxNode*)d);
            mxParseMisc(&p, (MxNode*)d);
        }
        mxSkipWs(&p);
        if (!p.error) {
            if (p.pos >= p.len || p.s[p.pos] != L'<') {
                mxParseErrorAt(&p, L"Root element is missing.");
            } else {
                MxNode* root = mxParseElement(&p);
                if (root) {
                    mxNodeAppend((MxNode*)d, root);
                    mxRelease((MxObj*)root);
                    mxNodeResolveNs((MxNode*)d);
                    mxParseMisc(&p, (MxNode*)d);
                    mxSkipWs(&p);
                    if (!p.error && p.pos < p.len) mxParseErrorAt(&p, L"Extra content at the end of the document");
                }
            }
        }
    }

    // fill parseError state
    extern void mxDocSetParseError(MxDoc* d, int code, const wchar_t* reason,
                                   const wchar_t* url, const wchar_t* src, int line, int col, int filepos);
    if (p.error) {
        d->parsed = 0;
        mxDocSetReady(d, 4);
        mxDocClearChildren(d);
        mxDocSetParseError(d, (int)0xC00CE556, p.errReason, d->url, p.s, p.errLine, p.errCol, p.errPos);
        return 0;
    }
    d->parsed = 1;
    mxDocSetReady(d, 4);
    mxDocSetParseError(d, 0, L"", d->url ? d->url : L"", L"", 0, 0, 0);
    // b971: validateOnParse — only when a schema cache with entries is attached
    if (d->validateOnParse && d->schemas && ((MxObj*)d->schemas)->kind == MX_K_SCHEMA) {
        if (!mxDocValidateSchema(d)) { d->parsed = 0; return 0; }
    }
    return 1;
}

// Convert raw bytes to UTF-16 using BOM / XML declaration encoding
static wchar_t* mxDecodeXmlBytes(const unsigned char* data, DWORD len, DWORD* outChars) {
    if (outChars) *outChars = 0;
    if (!data) return mxDup(L"");
    DWORD off = 0;
    int enc = 0; // 0 = utf8 (or ACP fallback), 1 = utf16le, 2 = utf16be
    if (len >= 3 && data[0] == 0xEF && data[1] == 0xBB && data[2] == 0xBF) { enc = 0; off = 3; }
    else if (len >= 2 && data[0] == 0xFF && data[1] == 0xFE) { enc = 1; off = 2; }
    else if (len >= 2 && data[0] == 0xFE && data[1] == 0xFF) { enc = 2; off = 2; }
    else if (len >= 4 && data[0] == 0x3C && data[1] == 0 && data[2] == 0x3F && data[3] == 0) { enc = 1; }
    else if (len >= 4 && data[0] == 0 && data[1] == 0x3C && data[2] == 0 && data[3] == 0x3F) { enc = 2; }

    if (enc == 1 || enc == 2) {
        DWORD n = (len - off) / 2;
        wchar_t* out = (wchar_t*)malloc((size_t)(n + 1) * sizeof(wchar_t));
        if (!out) return NULL;
        const unsigned char* p = data + off;
        for (DWORD i = 0; i < n; i++) {
            unsigned short u = (enc == 1) ? (unsigned short)(p[i * 2] | (p[i * 2 + 1] << 8))
                                          : (unsigned short)((p[i * 2] << 8) | p[i * 2 + 1]);
            out[i] = (wchar_t)u;
        }
        out[n] = 0;
        if (outChars) *outChars = n;
        return out;
    }

    // detect encoding="..." in declaration (ASCII)
    UINT cp = CP_UTF8;
    const char* ascii = (const char*)(data + off);
    DWORD scan = len - off > 256 ? 256 : len - off;
    for (DWORD i = 0; i + 9 < scan; i++) {
        if (ascii[i] == 'e' && _strnicmp(ascii + i, "encoding", 8) == 0) {
            DWORD j = i + 8;
            while (j < scan && (ascii[j] == ' ' || ascii[j] == '=' || ascii[j] == '\t')) j++;
            if (j < scan && (ascii[j] == '"' || ascii[j] == '\'')) {
                char q = ascii[j++];
                char eb[32]; int k = 0;
                while (j < scan && ascii[j] != q && k < 31) eb[k++] = ascii[j++];
                eb[k] = 0;
                if (_stricmp(eb, "utf-8") == 0 || _stricmp(eb, "utf8") == 0) cp = CP_UTF8;
                else if (_stricmp(eb, "gb2312") == 0 || _stricmp(eb, "gbk") == 0 || _stricmp(eb, "gb18030") == 0) cp = 936;
                else if (_stricmp(eb, "iso-8859-1") == 0 || _stricmp(eb, "windows-1252") == 0) cp = 1252;
            }
            break;
        }
    }
    int n = MultiByteToWideChar(cp, 0, (const char*)(data + off), (int)(len - off), NULL, 0);
    if (n <= 0 && cp != CP_ACP) {
        cp = CP_ACP;
        n = MultiByteToWideChar(cp, 0, (const char*)(data + off), (int)(len - off), NULL, 0);
    }
    if (n <= 0) return mxDup(L"");
    wchar_t* out = (wchar_t*)malloc((size_t)(n + 1) * sizeof(wchar_t));
    if (!out) return NULL;
    MultiByteToWideChar(cp, 0, (const char*)(data + off), (int)(len - off), out, n);
    out[n] = 0;
    if (outChars) *outChars = (DWORD)n;
    return out;
}

static wchar_t* mxReadFileText(const wchar_t* path, DWORD* outBytes) {
    if (outBytes) *outBytes = 0;
    HANDLE h = CreateFileW(path, GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE, NULL,
                           OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, NULL);
    if (h == INVALID_HANDLE_VALUE) return NULL;
    DWORD sz = GetFileSize(h, NULL);
    if (sz == INVALID_FILE_SIZE || sz > 64 * 1024 * 1024) { CloseHandle(h); return NULL; }
    unsigned char* buf = (unsigned char*)malloc(sz + 1);
    if (!buf) { CloseHandle(h); return NULL; }
    DWORD got = 0;
    BOOL ok = ReadFile(h, buf, sz, &got, NULL);
    CloseHandle(h);
    if (!ok) { free(buf); return NULL; }
    buf[got] = 0;
    wchar_t* txt = mxDecodeXmlBytes(buf, got, NULL);
    free(buf);
    if (outBytes) *outBytes = got;
    return txt;
}

static int mxWriteFileText(const wchar_t* path, const wchar_t* text) {
    int n = (int)wcslen(text ? text : L"");
    int bytes = WideCharToMultiByte(CP_UTF8, 0, text ? text : L"", n, NULL, 0, NULL, NULL);
    if (bytes < 0) return 0;
    char* buf = (char*)malloc((size_t)bytes + 1);
    if (!buf) return 0;
    WideCharToMultiByte(CP_UTF8, 0, text ? text : L"", n, buf, bytes, NULL, NULL);
    HANDLE h = CreateFileW(path, GENERIC_WRITE, 0, NULL, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, NULL);
    if (h == INVALID_HANDLE_VALUE) { free(buf); return 0; }
    DWORD wr = 0;
    BOOL ok = WriteFile(h, buf, (DWORD)bytes, &wr, NULL);
    CloseHandle(h);
    free(buf);
    return ok && (int)wr == bytes;
}

// ===========================================================================
// XPath subset evaluator
// ===========================================================================

typedef struct MxNodeSet {
    MxNode** items;
    int count;
    int cap;
} MxNodeSet;

static void mxNsInit(MxNodeSet* s) { s->items = NULL; s->count = 0; s->cap = 0; }
static void mxNsFree(MxNodeSet* s) {
    if (!s) return;
    for (int i = 0; i < s->count; i++) if (s->items[i]) mxRelease((MxObj*)s->items[i]);
    free(s->items);
    s->items = NULL; s->count = 0; s->cap = 0;
}
static int mxNsContains(MxNodeSet* s, MxNode* n) {
    for (int i = 0; i < s->count; i++) if (s->items[i] == n) return 1;
    return 0;
}
static void mxNsAdd(MxNodeSet* s, MxNode* n, int dedupe) {
    if (!n) return;
    if (dedupe && mxNsContains(s, n)) return;
    if (s->count >= s->cap) {
        int nc = s->cap ? s->cap * 2 : 8;
        MxNode** ni = (MxNode**)realloc(s->items, (size_t)nc * sizeof(MxNode*));
        if (!ni) return;
        s->items = ni; s->cap = nc;
    }
    mxAddRef((MxObj*)n);
    s->items[s->count++] = n;
}
static void mxNsAddMoved(MxNodeSet* s, MxNode* n) {
    if (!n) return;
    if (s->count >= s->cap) {
        int nc = s->cap ? s->cap * 2 : 8;
        MxNode** ni = (MxNode**)realloc(s->items, (size_t)nc * sizeof(MxNode*));
        if (!ni) { mxRelease((MxObj*)n); return; }
        s->items = ni; s->cap = nc;
    }
    s->items[s->count++] = n;   // takes the caller's ref
}

typedef struct MxVar { wchar_t* name; wchar_t* val; } MxVar;
typedef struct MxVarCtx { MxVar vars[64]; int n; } MxVarCtx;

static const wchar_t* mxVarGet(MxVarCtx* vc, const wchar_t* name, int len) {
    if (!vc) return NULL;
    for (int i = vc->n - 1; i >= 0; i--) {
        if ((int)wcslen(vc->vars[i].name) == len && wcsncmp(vc->vars[i].name, name, len) == 0)
            return vc->vars[i].val ? vc->vars[i].val : L"";
    }
    return NULL;
}
static void mxVarSet(MxVarCtx* vc, const wchar_t* name, const wchar_t* val) {
    if (!vc || !name) return;
    for (int i = vc->n - 1; i >= 0; i--) {
        if (_wcsicmp(vc->vars[i].name, name) == 0) { mxSetStr(&vc->vars[i].val, val); return; }
    }
    if (vc->n >= 64) return;
    vc->vars[vc->n].name = mxDup(name);
    vc->vars[vc->n].val = mxDup(val ? val : L"");
    vc->n++;
}
static void mxVarCtxClear(MxVarCtx* vc) {
    if (!vc) return;
    for (int i = 0; i < vc->n; i++) { free(vc->vars[i].name); free(vc->vars[i].val); }
    vc->n = 0;
}

// selectionNamespaces map: "xmlns:p='urn:x' xmlns='urn:def'"
typedef struct MxSelNs { wchar_t prefix[32]; wchar_t uri[256]; } MxSelNs;
static int mxParseSelNs(const wchar_t* s, MxSelNs* out, int maxOut) {
    int n = 0;
    if (!s || !out) return 0;
    const wchar_t* p = s;
    while (*p && n < maxOut) {
        while (*p && mxIsWs(*p)) p++;
        if (!*p) break;
        if (wcsncmp(p, L"xmlns", 5) != 0) { while (*p && !mxIsWs(*p)) p++; continue; }
        p += 5;
        wchar_t pre[32] = L"";
        if (*p == L':') {
            p++;
            int k = 0;
            while (*p && *p != L'=' && !mxIsWs(*p) && k < 31) pre[k++] = *p++;
            pre[k] = 0;
        }
        while (*p && (*p == L'=' || mxIsWs(*p))) p++;
        if (*p != L'"' && *p != L'\'') { while (*p && !mxIsWs(*p)) p++; continue; }
        wchar_t q = *p++;
        int k = 0;
        while (*p && *p != q && k < 255) out[n].uri[k++] = *p++;
        out[n].uri[k] = 0;
        if (*p == q) p++;
        wcsncpy(out[n].prefix, pre, 31);
        out[n].prefix[31] = 0;
        n++;
    }
    return n;
}

static const wchar_t* mxNodeNsUri(MxNode* n) {
    if (!n) return L"";
    if (n->nsuri) return n->nsuri;
    return L"";
}

// forward declarations
static void mxXpSelect(MxNode* context, const wchar_t* expr, MxDoc* doc, MxVarCtx* vc, MxNodeSet* out);
static void mxXpStringValue(MxNode* node, int pos, int size, const wchar_t* expr, MxDoc* doc,
                            MxVarCtx* vc, MxBuf* out);
static int mxXpEvalBoolAt(MxNode* node, int pos, int size, const wchar_t* s, int len,
                          MxDoc* doc, MxVarCtx* vc);
static int mxXsltMatchScore(const wchar_t* pattern, MxNode* node, MxDoc* doc);
static wchar_t* mxFetchUrlText(const wchar_t* url);
// b969: res:// URL helpers (defined near the XHR block)
static int mxResToPath(const wchar_t* url, wchar_t* out, int cap);
static unsigned char* mxReadFileBytesAlloc(const wchar_t* path, DWORD* outLen);

// b966: xsl:key 定义（key() 函数用，全局由 mxTransformAlloc 在每次转换时重填）
typedef struct MxXsltKeyDef { wchar_t* name; wchar_t* match; wchar_t* use; } MxXsltKeyDef;
static MxXsltKeyDef g_mxXsltKeys[32];
static int g_mxXsltNKeys = 0;

static int mxIsDigitW(wchar_t c) { return c >= L'0' && c <= L'9'; }

static int mxStrIsNumber(const wchar_t* s) {
    if (!s) return 0;
    while (*s && mxIsWs(*s)) s++;
    if (*s == L'-' || *s == L'+') s++;
    int digits = 0;
    while (mxIsDigitW(*s)) { s++; digits++; }
    if (*s == L'.') { s++; while (mxIsDigitW(*s)) { s++; digits++; } }
    if (!digits) return 0;
    while (*s && mxIsWs(*s)) s++;
    return *s == 0;
}
static double mxStrToNum(const wchar_t* s) {
    if (!s) return 0.0;
    wchar_t* end = NULL;
    double d = wcstod(s, &end);
    return (end == s) ? 0.0 : d;
}
static void mxNumToStr(double d, MxBuf* b) {
    wchar_t tmp[64];
    if (d == (double)(long long)d && d > -1e15 && d < 1e15)
        _snwprintf(tmp, 63, L"%lld", (long long)d);
    else
        _snwprintf(tmp, 63, L"%.15g", d);
    tmp[63] = 0;
    mxBufPut(b, tmp);
}

// Trim [s, s+len)
static void mxTrimRange(const wchar_t* s, int len, const wchar_t** out, int* outLen) {
    while (len > 0 && mxIsWs(*s)) { s++; len--; }
    while (len > 0 && mxIsWs(s[len - 1])) len--;
    *out = s; *outLen = len;
}

// Find top-level operator (outside quotes/parens/brackets). Returns index or -1.
static int mxFindTopOp(const wchar_t* s, int len, const wchar_t* op, int wordOp) {
    int depth = 0;
    wchar_t q = 0;
    int olen = (int)wcslen(op);
    for (int i = 0; i <= len - olen; i++) {
        wchar_t c = s[i];
        if (q) { if (c == q) q = 0; continue; }
        if (c == L'"' || c == L'\'') { q = c; continue; }
        if (c == L'(' || c == L'[') { depth++; continue; }
        if (c == L')' || c == L']') { if (depth > 0) depth--; continue; }
        if (depth != 0) continue;
        if (wcsncmp(s + i, op, olen) == 0) {
            if (wordOp) {
                int okL = (i == 0) || !mxIsNameChar(s[i - 1]);
                int okR = (i + olen >= len) || !mxIsNameChar(s[i + olen]);
                if (!okL || !okR) continue;
            }
            return i;
        }
    }
    return -1;
}

// Split a function call "name(args)" into name and args range. Returns 1 on success.
static int mxSplitFunc(const wchar_t* s, int len, const wchar_t** name, int* nameLen,
                       const wchar_t** args, int* argsLen) {
    mxTrimRange(s, len, &s, &len);
    int i = 0;
    while (i < len && (mxIsNameChar(s[i]) || s[i] == L'-')) i++;
    if (i == 0 || i >= len || s[i] != L'(') return 0;
    if (s[len - 1] != L')') return 0;
    // ensure outer parens match
    int depth = 0; wchar_t q = 0;
    for (int k = i; k < len; k++) {
        wchar_t c = s[k];
        if (q) { if (c == q) q = 0; continue; }
        if (c == L'"' || c == L'\'') { q = c; continue; }
        if (c == L'(') depth++;
        else if (c == L')') {
            depth--;
            if (depth == 0 && k != len - 1) return 0;
        }
    }
    if (depth != 0) return 0;
    *name = s; *nameLen = i;
    *args = s + i + 1; *argsLen = len - i - 2;
    return 1;
}

// Split args by top-level comma
static int mxSplitArgs(const wchar_t* s, int len, const wchar_t** parts, int* lens, int maxParts) {
    int n = 0, start = 0, depth = 0; wchar_t q = 0;
    for (int i = 0; i <= len; i++) {
        wchar_t c = (i < len) ? s[i] : L',';
        if (q) { if (c == q) q = 0; continue; }
        if (c == L'"' || c == L'\'') { q = c; continue; }
        if (c == L'(' || c == L'[') depth++;
        else if (c == L')' || c == L']') { if (depth > 0) depth--; }
        if (c == L',' && depth == 0 && i <= len) {
            if (n < maxParts) {
                parts[n] = s + start;
                lens[n] = i - start;
                n++;
            }
            start = i + 1;
        }
    }
    return n;
}

static int mxNodeMatchesNameTest(MxNode* n, const wchar_t* name, int nlen, MxDoc* doc) {
    if (!n || !name) return 0;
    if (nlen == 1 && name[0] == L'*') return n->ntype == MX_N_ELEMENT || n->ntype == MX_N_ATTR;
    const wchar_t* colon = NULL;
    for (int i = 0; i < nlen; i++) if (name[i] == L':') { colon = name + i; break; }
    if (colon) {
        int plen = (int)(colon - name);
        const wchar_t* loc = colon + 1;
        int llen = nlen - plen - 1;
        if (llen == 1 && loc[0] == L'*') {
            // prefix:* — match local name any, namespace prefix resolved
            const wchar_t* nodeName = n->name ? n->name : L"";
            const wchar_t* nc = wcschr(nodeName, L':');
            if (!nc) return 0;
            return (int)(nc - nodeName) == plen && _wcsnicmp(nodeName, name, plen) == 0;
        }
        // resolve prefix in selectionNamespaces map
        MxSelNs ns[32];
        int nn = doc ? mxParseSelNs(doc->selNamespaces, ns, 32) : 0;
        const wchar_t* uri = NULL;
        for (int i = 0; i < nn; i++) {
            if ((int)wcslen(ns[i].prefix) == plen && _wcsnicmp(ns[i].prefix, name, plen) == 0) {
                uri = ns[i].uri; break;
            }
        }
        if (uri) {
            if (_wcsicmp(mxNodeNsUri(n), uri) != 0) return 0;
            const wchar_t* locn = mxLocalName(n->name ? n->name : L"");
            return (int)wcslen(locn) == llen && wcsncmp(locn, loc, llen) == 0;
        }
        // fallback: literal qname match
        return (int)wcslen(n->name ? n->name : L"") == nlen && wcsncmp(n->name ? n->name : L"", name, nlen) == 0;
    }
    const wchar_t* locn = mxLocalName(n->name ? n->name : L"");
    if ((int)wcslen(locn) == nlen && wcsncmp(locn, name, nlen) == 0) return 1;
    return 0;
}

// Collect descendants (optionally including self)
static void mxCollectDesc(MxNode* n, MxNodeSet* out, int includeSelf, int dedupe) {
    if (!n) return;
    if (includeSelf) mxNsAdd(out, n, dedupe);
    for (int i = 0; i < n->nkids; i++) mxCollectDesc(n->kids[i], out, 1, dedupe);
}

// Apply one location step to current set.
static void mxXpApplyStep(MxNodeSet* cur, int axis, int test, const wchar_t* name, int nlen,
                          const wchar_t* const* preds, const int* predLens, int npreds,
                          MxDoc* doc, MxVarCtx* vc, MxNodeSet* out) {
    MxNodeSet cand; mxNsInit(&cand);
    for (int i = 0; i < cur->count; i++) {
        MxNode* n = cur->items[i];
        if (!n) continue;
        if (axis == 0) { // child
            for (int k = 0; k < n->nkids; k++) {
                MxNode* c = n->kids[k];
                if (test == 3) mxNsAdd(&cand, c, 1);
                else if (test == 2) { if (c->ntype == MX_N_TEXT || c->ntype == MX_N_CDATA) mxNsAdd(&cand, c, 1); }
                else if (test == 4) { if (c->ntype == MX_N_COMMENT) mxNsAdd(&cand, c, 1); }
                else if (test == 5) { if (c->ntype == MX_N_PI) mxNsAdd(&cand, c, 1); }
                else if (test == 1) { if (c->ntype == MX_N_ELEMENT) mxNsAdd(&cand, c, 1); }
                else if (c->ntype == MX_N_ELEMENT && mxNodeMatchesNameTest(c, name, nlen, doc)) mxNsAdd(&cand, c, 1);
            }
        } else if (axis == 1) { // attribute
            if (n->ntype == MX_N_ELEMENT) {
                for (int k = 0; k < n->nattrs; k++) {
                    MxNode* a = n->attrs[k];
                    if (test == 3 || test == 1) mxNsAdd(&cand, a, 1);
                    else if (mxNodeMatchesNameTest(a, name, nlen, doc)) mxNsAdd(&cand, a, 1);
                }
            }
        } else if (axis == 2) { // self
            if (test == 3) mxNsAdd(&cand, n, 1);
            else if (test == 1 && (n->ntype == MX_N_ELEMENT || n->ntype == MX_N_ATTR)) mxNsAdd(&cand, n, 1);
            else if (test == 0 && mxNodeMatchesNameTest(n, name, nlen, doc)) mxNsAdd(&cand, n, 1);
            else if (test == 2 && (n->ntype == MX_N_TEXT || n->ntype == MX_N_CDATA)) mxNsAdd(&cand, n, 1);
        } else if (axis == 3) { // parent
            MxNode* par = n->parent;
            if (!par && n->attrOwner) par = n->attrOwner;
            if (par) {
                if (test == 3) mxNsAdd(&cand, par, 1);
                else if (test == 1 && par->ntype == MX_N_ELEMENT) mxNsAdd(&cand, par, 1);
                else if (test == 0 && mxNodeMatchesNameTest(par, name, nlen, doc)) mxNsAdd(&cand, par, 1);
            }
        } else if (axis == 4 || axis == 5) { // descendant / descendant-or-self
            MxNodeSet tmp; mxNsInit(&tmp);
            mxCollectDesc(n, &tmp, axis == 5 ? 1 : 0, 1);
            for (int k = 0; k < tmp.count; k++) {
                MxNode* c = tmp.items[k];
                if (test == 3) mxNsAdd(&cand, c, 1);
                else if (test == 2) { if (c->ntype == MX_N_TEXT || c->ntype == MX_N_CDATA) mxNsAdd(&cand, c, 1); }
                else if (test == 4) { if (c->ntype == MX_N_COMMENT) mxNsAdd(&cand, c, 1); }
                else if (test == 5) { if (c->ntype == MX_N_PI) mxNsAdd(&cand, c, 1); }
                else if (test == 1) { if (c->ntype == MX_N_ELEMENT) mxNsAdd(&cand, c, 1); }
                else if (c->ntype == MX_N_ELEMENT && mxNodeMatchesNameTest(c, name, nlen, doc)) mxNsAdd(&cand, c, 1);
            }
            mxNsFree(&tmp);
        } else if (axis == 6) { // ancestor
            for (MxNode* par = n->parent; par; par = par->parent) {
                if (test == 3) mxNsAdd(&cand, par, 1);
                else if (test == 1 && par->ntype == MX_N_ELEMENT) mxNsAdd(&cand, par, 1);
                else if (test == 0 && mxNodeMatchesNameTest(par, name, nlen, doc)) mxNsAdd(&cand, par, 1);
            }
        } else if (axis == 7 || axis == 8) { // following-sibling / preceding-sibling
            MxNode* par = n->parent;
            if (par) {
                int idx = mxNodeIndexOf(par, n);
                if (axis == 7) {
                    for (int k = idx + 1; k < par->nkids; k++) {
                        MxNode* c = par->kids[k];
                        if (test == 3) mxNsAdd(&cand, c, 1);
                        else if (test == 2 && (c->ntype == MX_N_TEXT || c->ntype == MX_N_CDATA)) mxNsAdd(&cand, c, 1);
                        else if (test == 1 && c->ntype == MX_N_ELEMENT) mxNsAdd(&cand, c, 1);
                        else if (test == 0 && c->ntype == MX_N_ELEMENT && mxNodeMatchesNameTest(c, name, nlen, doc)) mxNsAdd(&cand, c, 1);
                    }
                } else {
                    for (int k = 0; k < idx; k++) {
                        MxNode* c = par->kids[k];
                        if (test == 3) mxNsAdd(&cand, c, 1);
                        else if (test == 2 && (c->ntype == MX_N_TEXT || c->ntype == MX_N_CDATA)) mxNsAdd(&cand, c, 1);
                        else if (test == 1 && c->ntype == MX_N_ELEMENT) mxNsAdd(&cand, c, 1);
                        else if (test == 0 && c->ntype == MX_N_ELEMENT && mxNodeMatchesNameTest(c, name, nlen, doc)) mxNsAdd(&cand, c, 1);
                    }
                }
            }
        } else if (axis == 9) { // ancestor-or-self
            for (MxNode* par = n; par; par = par->parent) {
                if (test == 3) mxNsAdd(&cand, par, 1);
                else if (test == 1 && par->ntype == MX_N_ELEMENT) mxNsAdd(&cand, par, 1);
                else if (test == 0 && mxNodeMatchesNameTest(par, name, nlen, doc)) mxNsAdd(&cand, par, 1);
            }
        } else if (axis == 10 || axis == 11) { // following / preceding
            MxNode* root = n;
            while (root->parent) root = root->parent;
            MxNodeSet all; mxNsInit(&all);
            mxCollectDesc(root, &all, 1, 1);
            int idx = -1;
            for (int k = 0; k < all.count; k++) if (all.items[k] == n) { idx = k; break; }
            if (idx >= 0) {
                for (int k = 0; k < all.count; k++) {
                    MxNode* c = all.items[k];
                    int ok = 1;
                    if (axis == 10) {
                        if (k <= idx) continue;
                        for (MxNode* q = c->parent; q; q = q->parent) if (q == n) { ok = 0; break; }
                    } else {
                        if (k >= idx) continue;
                        for (MxNode* q = n->parent; q; q = q->parent) if (q == c) { ok = 0; break; }
                    }
                    if (!ok) continue;
                    if (test == 3) mxNsAdd(&cand, c, 1);
                    else if (test == 2) { if (c->ntype == MX_N_TEXT || c->ntype == MX_N_CDATA) mxNsAdd(&cand, c, 1); }
                    else if (test == 4) { if (c->ntype == MX_N_COMMENT) mxNsAdd(&cand, c, 1); }
                    else if (test == 5) { if (c->ntype == MX_N_PI) mxNsAdd(&cand, c, 1); }
                    else if (test == 1) { if (c->ntype == MX_N_ELEMENT) mxNsAdd(&cand, c, 1); }
                    else if (c->ntype == MX_N_ELEMENT && mxNodeMatchesNameTest(c, name, nlen, doc)) mxNsAdd(&cand, c, 1);
                }
            }
            mxNsFree(&all);
        }
    }

    // predicates
    for (int pi = 0; pi < npreds && cand.count > 0; pi++) {
        MxNodeSet next; mxNsInit(&next);
        int sz = cand.count;
        for (int i = 0; i < cand.count; i++) {
            MxNode* n = cand.items[i];
            int keep = 0;
            const wchar_t* pe = preds[pi];
            int plen = predLens[pi];
            const wchar_t* ts; int tl;
            mxTrimRange(pe, plen, &ts, &tl);
            if (tl > 0 && mxStrIsNumber(mxDupN(ts, tl))) {
                double d = mxStrToNum(ts);
                keep = ((int)(d + 0.5) == i + 1);
            } else {
                keep = mxXpEvalBoolAt(n, i + 1, sz, ts, tl, doc, vc);
            }
            if (keep) mxNsAdd(&next, n, 1);
        }
        mxNsFree(&cand);
        cand = next;
    }
    for (int i = 0; i < cand.count; i++) mxNsAdd(out, cand.items[i], 1);
    mxNsFree(&cand);
}

// Evaluate boolean predicate expression on context node.
static int mxXpEvalBoolAt(MxNode* node, int pos, int size, const wchar_t* s, int len,
                          MxDoc* doc, MxVarCtx* vc) {
    mxTrimRange(s, len, &s, &len);
    if (len <= 0) return 0;

    // outer parens
    if (s[0] == L'(' && s[len - 1] == L')') {
        int depth = 0; wchar_t q = 0; int outer = 1;
        for (int i = 0; i < len; i++) {
            wchar_t c = s[i];
            if (q) { if (c == q) q = 0; continue; }
            if (c == L'"' || c == L'\'') { q = c; continue; }
            if (c == L'(') depth++;
            else if (c == L')') { depth--; if (depth == 0 && i != len - 1) { outer = 0; break; } }
        }
        if (outer) return mxXpEvalBoolAt(node, pos, size, s + 1, len - 2, doc, vc);
    }

    int idx = mxFindTopOp(s, len, L"or", 1);
    if (idx >= 0) {
        if (mxXpEvalBoolAt(node, pos, size, s, idx, doc, vc)) return 1;
        return mxXpEvalBoolAt(node, pos, size, s + idx + 2, len - idx - 2, doc, vc);
    }
    idx = mxFindTopOp(s, len, L"and", 1);
    if (idx >= 0) {
        if (!mxXpEvalBoolAt(node, pos, size, s, idx, doc, vc)) return 0;
        return mxXpEvalBoolAt(node, pos, size, s + idx + 3, len - idx - 3, doc, vc);
    }

    static const wchar_t* ops[] = { L"!=", L"<=", L">=", L"=", L"<", L">" };
    for (int oi = 0; oi < 6; oi++) {
        int opIdx = mxFindTopOp(s, len, ops[oi], 0);
        if (opIdx >= 0) {
            const wchar_t* op = ops[oi];
            MxBuf lv, rv; mxBufInit(&lv); mxBufInit(&rv);
            mxXpStringValue(node, pos, size, mxDupN(s, opIdx), doc, vc, &lv);
            mxXpStringValue(node, pos, size, mxDupN(s + opIdx + (int)wcslen(op), len - opIdx - (int)wcslen(op)), doc, vc, &rv);
            const wchar_t* ls = lv.p ? lv.p : L"";
            const wchar_t* rs = rv.p ? rv.p : L"";
            int res = 0;
            if (wcscmp(op, L"=") == 0) res = (wcscmp(ls, rs) == 0);
            else if (wcscmp(op, L"!=") == 0) res = (wcscmp(ls, rs) != 0);
            else {
                double a = mxStrToNum(ls), b = mxStrToNum(rs);
                if (wcscmp(op, L"<") == 0) res = a < b;
                else if (wcscmp(op, L"<=") == 0) res = a <= b;
                else if (wcscmp(op, L">") == 0) res = a > b;
                else res = a >= b;
            }
            mxBufFree(&lv); mxBufFree(&rv);
            return res;
        }
    }

    // function call
    const wchar_t* fname = NULL; int fnLen = 0;
    const wchar_t* fargs = NULL; int faLen = 0;
    if (mxSplitFunc(s, len, &fname, &fnLen, &fargs, &faLen)) {
        if (fnLen == 4 && _wcsnicmp(fname, L"true", 4) == 0) return 1;
        if (fnLen == 5 && _wcsnicmp(fname, L"false", 5) == 0) return 0;
        if (fnLen == 3 && _wcsnicmp(fname, L"not", 3) == 0)
            return !mxXpEvalBoolAt(node, pos, size, fargs, faLen, doc, vc);
        if (fnLen == 4 && _wcsnicmp(fname, L"text", 4) == 0)
            return mxNodeTextAlloc(node)[0] != 0;
        if (fnLen == 4 && _wcsnicmp(fname, L"node", 4) == 0) return 1;
        if (fnLen == 7 && _wcsnicmp(fname, L"comment", 7) == 0) return node && node->ntype == MX_N_COMMENT;
        if (fnLen == 22 && _wcsnicmp(fname, L"processing-instruction", 22) == 0) return node && node->ntype == MX_N_PI;
        if (fnLen == 8 && _wcsnicmp(fname, L"position", 8) == 0) return pos;
        if (fnLen == 4 && _wcsnicmp(fname, L"last", 4) == 0) return size;
        if (fnLen == 5 && _wcsnicmp(fname, L"count", 5) == 0) {
            MxNodeSet ns; mxNsInit(&ns);
            mxXpSelect(node, mxDupN(fargs, faLen), doc, vc, &ns);
            int c = ns.count; mxNsFree(&ns); return c;
        }
        if (fnLen == 8 && _wcsnicmp(fname, L"contains", 8) == 0) {
            const wchar_t* parts[2]; int lens[2];
            if (mxSplitArgs(fargs, faLen, parts, lens, 2) == 2) {
                MxBuf a, b; mxBufInit(&a); mxBufInit(&b);
                mxXpStringValue(node, pos, size, mxDupN(parts[0], lens[0]), doc, vc, &a);
                mxXpStringValue(node, pos, size, mxDupN(parts[1], lens[1]), doc, vc, &b);
                int r = (a.p && b.p) ? (wcsstr(a.p, b.p) != NULL) : 0;
                mxBufFree(&a); mxBufFree(&b); return r;
            }
            return 0;
        }
        if (fnLen == 11 && _wcsnicmp(fname, L"starts-with", 11) == 0) {
            const wchar_t* parts[2]; int lens[2];
            if (mxSplitArgs(fargs, faLen, parts, lens, 2) == 2) {
                MxBuf a, b; mxBufInit(&a); mxBufInit(&b);
                mxXpStringValue(node, pos, size, mxDupN(parts[0], lens[0]), doc, vc, &a);
                mxXpStringValue(node, pos, size, mxDupN(parts[1], lens[1]), doc, vc, &b);
                int r = (a.p && b.p) ? (wcsncmp(a.p, b.p, wcslen(b.p)) == 0) : 0;
                mxBufFree(&a); mxBufFree(&b); return r;
            }
            return 0;
        }
        // string-length / number / string / boolean / name / local-name
        MxBuf v; mxBufInit(&v);
        wchar_t* tmpS = mxDupN(s, len);
        mxXpStringValue(node, pos, size, tmpS, doc, vc, &v);
        free(tmpS);
        int r = (v.p && v.p[0]) ? 1 : 0;
        mxBufFree(&v);
        return r;
    }

    // bare path / literal: non-empty nodeset or non-empty string
    if (s[0] == L'"' || s[0] == L'\'') {
        return len > 2;
    }
    if (mxStrIsNumber(mxDupN(s, len))) return mxStrToNum(s) != 0.0;
    MxNodeSet ns; mxNsInit(&ns);
    mxXpSelect(node, mxDupN(s, len), doc, vc, &ns);
    int r = ns.count > 0;
    mxNsFree(&ns);
    return r;
}

// Convert expression to string value (first node in set / literal / function).
static void mxXpStringValue(MxNode* node, int pos, int size, const wchar_t* expr, MxDoc* doc,
                            MxVarCtx* vc, MxBuf* out) {
    if (!expr) return;
    int len = (int)wcslen(expr);
    mxTrimRange(expr, len, &expr, &len);
    if (len <= 0) return;

    // literal string
    if (len >= 2 && (expr[0] == L'"' || expr[0] == L'\'') && expr[len - 1] == expr[0]) {
        mxBufPutN(out, expr + 1, len - 2);
        return;
    }
    // number literal
    {
        wchar_t* tmp = mxDupN(expr, len);
        if (mxStrIsNumber(tmp)) {
            mxNumToStr(mxStrToNum(tmp), out);
            free(tmp);
            return;
        }
        free(tmp);
    }
    // variable
    if (expr[0] == L'$') {
        const wchar_t* v = mxVarGet(vc, expr + 1, len - 1);
        if (v) mxBufPut(out, v);
        return;
    }
    // function call
    const wchar_t* fname = NULL; int fnLen = 0;
    const wchar_t* fargs = NULL; int faLen = 0;
    if (mxSplitFunc(expr, len, &fname, &fnLen, &fargs, &faLen)) {
        if (fnLen == 7 && _wcsnicmp(fname, L"boolean", 7) == 0) {
            int b = mxXpEvalBoolAt(node, pos, size, fargs, faLen, doc, vc);
            mxBufPut(out, b ? L"true" : L"false");
            return;
        }
        if (fnLen == 6 && _wcsnicmp(fname, L"number", 6) == 0) {
            MxBuf t; mxBufInit(&t);
            mxXpStringValue(node, pos, size, mxDupN(fargs, faLen), doc, vc, &t);
            mxNumToStr(mxStrToNum(t.p ? t.p : L""), out);
            mxBufFree(&t);
            return;
        }
        if (fnLen == 4 && _wcsnicmp(fname, L"name", 4) == 0) {
            if (faLen == 0) { mxBufPut(out, node ? (node->name ? node->name : L"") : L""); return; }
            MxNodeSet ns; mxNsInit(&ns);
            mxXpSelect(node, mxDupN(fargs, faLen), doc, vc, &ns);
            if (ns.count > 0) mxBufPut(out, ns.items[0]->name ? ns.items[0]->name : L"");
            mxNsFree(&ns);
            return;
        }
        if (fnLen == 10 && _wcsnicmp(fname, L"local-name", 10) == 0) {
            if (faLen == 0) { mxBufPut(out, node ? mxLocalName(node->name ? node->name : L"") : L""); return; }
            MxNodeSet ns; mxNsInit(&ns);
            mxXpSelect(node, mxDupN(fargs, faLen), doc, vc, &ns);
            if (ns.count > 0) mxBufPut(out, mxLocalName(ns.items[0]->name ? ns.items[0]->name : L""));
            mxNsFree(&ns);
            return;
        }
        if (fnLen == 5 && _wcsnicmp(fname, L"count", 5) == 0) {
            MxNodeSet ns; mxNsInit(&ns);
            mxXpSelect(node, mxDupN(fargs, faLen), doc, vc, &ns);
            mxNumToStr((double)ns.count, out);
            mxNsFree(&ns);
            return;
        }
        if (fnLen == 13 && _wcsnicmp(fname, L"string-length", 13) == 0) {
            MxBuf t; mxBufInit(&t);
            if (faLen > 0) mxXpStringValue(node, pos, size, mxDupN(fargs, faLen), doc, vc, &t);
            else if (node) { wchar_t* s = mxNodeTextAlloc(node); mxBufPut(&t, s); free(s); }
            mxNumToStr((double)(t.p ? (int)wcslen(t.p) : 0), out);
            mxBufFree(&t);
            return;
        }
        if (fnLen == 15 && _wcsnicmp(fname, L"normalize-space", 15) == 0) {
            MxBuf t; mxBufInit(&t);
            if (faLen > 0) mxXpStringValue(node, pos, size, mxDupN(fargs, faLen), doc, vc, &t);
            else if (node) { wchar_t* s = mxNodeTextAlloc(node); mxBufPut(&t, s); free(s); }
            const wchar_t* p = t.p ? t.p : L"";
            int first = 1;
            while (*p) {
                while (*p && mxIsWs(*p)) p++;
                if (!*p) break;
                if (!first) mxBufPutC(out, L' ');
                first = 0;
                while (*p && !mxIsWs(*p)) mxBufPutC(out, *p++);
            }
            mxBufFree(&t);
            return;
        }
        if (fnLen == 6 && _wcsnicmp(fname, L"concat", 6) == 0) {
            const wchar_t* parts[16]; int lens[16];
            int n = mxSplitArgs(fargs, faLen, parts, lens, 16);
            for (int i = 0; i < n; i++)
                mxXpStringValue(node, pos, size, mxDupN(parts[i], lens[i]), doc, vc, out);
            return;
        }
        if (fnLen == 9 && _wcsnicmp(fname, L"substring", 9) == 0) {
            const wchar_t* parts[3]; int lens[3];
            int n = mxSplitArgs(fargs, faLen, parts, lens, 3);
            MxBuf t; mxBufInit(&t);
            if (n >= 1) mxXpStringValue(node, pos, size, mxDupN(parts[0], lens[0]), doc, vc, &t);
            int start = 1;
            if (n >= 2) {
                MxBuf st; mxBufInit(&st);
                mxXpStringValue(node, pos, size, mxDupN(parts[1], lens[1]), doc, vc, &st);
                start = (int)mxStrToNum(st.p ? st.p : L"1");
                mxBufFree(&st);
            }
            int count = -1;
            if (n >= 3) {
                MxBuf ct; mxBufInit(&ct);
                mxXpStringValue(node, pos, size, mxDupN(parts[2], lens[2]), doc, vc, &ct);
                count = (int)mxStrToNum(ct.p ? ct.p : L"0");
                mxBufFree(&ct);
            }
            int slen = t.p ? (int)wcslen(t.p) : 0;
            int from = start - 1;
            if (from < 0) { count += from; from = 0; }
            if (count < 0) count = slen - from;
            if (from < slen && count > 0) {
                if (from + count > slen) count = slen - from;
                mxBufPutN(out, t.p + from, count);
            }
            mxBufFree(&t);
            return;
        }
        if (fnLen == 9 && _wcsnicmp(fname, L"translate", 9) == 0) {
            const wchar_t* parts[3]; int lens[3];
            int n = mxSplitArgs(fargs, faLen, parts, lens, 3);
            MxBuf s0, s1, s2; mxBufInit(&s0); mxBufInit(&s1); mxBufInit(&s2);
            if (n >= 1) mxXpStringValue(node, pos, size, mxDupN(parts[0], lens[0]), doc, vc, &s0);
            if (n >= 2) mxXpStringValue(node, pos, size, mxDupN(parts[1], lens[1]), doc, vc, &s1);
            if (n >= 3) mxXpStringValue(node, pos, size, mxDupN(parts[2], lens[2]), doc, vc, &s2);
            const wchar_t* src = s0.p ? s0.p : L"";
            const wchar_t* from = s1.p ? s1.p : L"";
            const wchar_t* to = s2.p ? s2.p : L"";
            int fl = (int)wcslen(from), tl = (int)wcslen(to);
            for (const wchar_t* p = src; *p; p++) {
                const wchar_t* hit = (fl > 0) ? wcschr(from, *p) : NULL;
                if (hit) {
                    int idx = (int)(hit - from);
                    if (idx < tl) mxBufPutC(out, to[idx]);
                } else {
                    mxBufPutC(out, *p);
                }
            }
            mxBufFree(&s0); mxBufFree(&s1); mxBufFree(&s2);
            return;
        }
        if ((fnLen == 16 && _wcsnicmp(fname, L"substring-before", 16) == 0) ||
            (fnLen == 15 && _wcsnicmp(fname, L"substring-after", 15) == 0)) {
            const wchar_t* parts[2]; int lens[2];
            if (mxSplitArgs(fargs, faLen, parts, lens, 2) == 2) {
                MxBuf a, b; mxBufInit(&a); mxBufInit(&b);
                mxXpStringValue(node, pos, size, mxDupN(parts[0], lens[0]), doc, vc, &a);
                mxXpStringValue(node, pos, size, mxDupN(parts[1], lens[1]), doc, vc, &b);
                const wchar_t* sa = a.p ? a.p : L"";
                const wchar_t* sb = b.p ? b.p : L"";
                const wchar_t* hit = sb[0] ? wcsstr(sa, sb) : NULL;
                if (hit) {
                    if (fnLen == 16) mxBufPutN(out, sa, (int)(hit - sa));
                    else mxBufPut(out, hit + wcslen(sb));
                }
                mxBufFree(&a); mxBufFree(&b);
            }
            return;
        }
        if (fnLen == 3 && _wcsnicmp(fname, L"sum", 3) == 0) {
            MxNodeSet ns; mxNsInit(&ns);
            mxXpSelect(node, mxDupN(fargs, faLen), doc, vc, &ns);
            double total = 0;
            for (int i = 0; i < ns.count; i++) {
                wchar_t* sv = mxNodeTextAlloc(ns.items[i]);
                total += mxStrToNum(sv);
                free(sv);
            }
            mxNsFree(&ns);
            mxNumToStr(total, out);
            return;
        }
        if ((fnLen == 5 && _wcsnicmp(fname, L"floor", 5) == 0) ||
            (fnLen == 7 && _wcsnicmp(fname, L"ceiling", 7) == 0) ||
            (fnLen == 5 && _wcsnicmp(fname, L"round", 5) == 0)) {
            MxBuf t; mxBufInit(&t);
            if (faLen > 0) mxXpStringValue(node, pos, size, mxDupN(fargs, faLen), doc, vc, &t);
            double d = mxStrToNum(t.p ? t.p : L"");
            double r = d;
            if (fnLen == 5 && fname[0] == L'f') r = floor(d);
            else if (fnLen == 7) r = ceil(d);
            else r = floor(d + 0.5);
            mxNumToStr(r, out);
            mxBufFree(&t);
            return;
        }
        if (fnLen == 13 && _wcsnicmp(fname, L"namespace-uri", 13) == 0) {
            if (faLen == 0) {
                const wchar_t* u = node ? mxNodeNsUri(node) : NULL;
                if (u) mxBufPut(out, u);
                return;
            }
            MxNodeSet ns; mxNsInit(&ns);
            mxXpSelect(node, mxDupN(fargs, faLen), doc, vc, &ns);
            if (ns.count > 0) {
                const wchar_t* u = mxNodeNsUri(ns.items[0]);
                if (u) mxBufPut(out, u);
            }
            mxNsFree(&ns);
            return;
        }
        if (fnLen == 6 && _wcsnicmp(fname, L"string", 6) == 0) {
            if (faLen > 0) mxXpStringValue(node, pos, size, mxDupN(fargs, faLen), doc, vc, out);
            else if (node) { wchar_t* s = mxNodeTextAlloc(node); mxBufPut(out, s); free(s); }
            return;
        }
        if (fnLen == 4 && _wcsnicmp(fname, L"text", 4) == 0) {
            if (node) { wchar_t* s = mxNodeTextAlloc(node); mxBufPut(out, s); free(s); }
            return;
        }
        if (fnLen == 6 && _wcsnicmp(fname, L"number", 6) == 0) return;
    }

    // path expression: evaluate, take string value of first node
    MxNodeSet ns; mxNsInit(&ns);
    mxXpSelect(node, mxDupN(expr, len), doc, vc, &ns);
    if (ns.count > 0) {
        MxNode* first = ns.items[0];
        if (first->ntype == MX_N_ATTR) {
            if (first->value) mxBufPut(out, first->value);
        } else {
            wchar_t* s = mxNodeTextAlloc(first);
            mxBufPut(out, s);
            free(s);
        }
    }
    mxNsFree(&ns);
}

// Parse and apply a location path.
static void mxXpSelect(MxNode* context, const wchar_t* expr, MxDoc* doc, MxVarCtx* vc, MxNodeSet* out) {
    if (!expr) return;
    int len = (int)wcslen(expr);
    mxTrimRange(expr, len, &expr, &len);
    if (len <= 0) return;

    // b966: key('name', 'value') — XSLT key() 函数（走 g_mxXsltKeys）
    {
        const wchar_t* kf = NULL; int kfl = 0;
        const wchar_t* ka = NULL; int kal = 0;
        if (g_mxXsltNKeys > 0 && mxSplitFunc(expr, len, &kf, &kfl, &ka, &kal) &&
            kfl == 3 && _wcsnicmp(kf, L"key", 3) == 0) {
            const wchar_t* parts[2]; int lens[2];
            if (mxSplitArgs(ka, kal, parts, lens, 2) == 2) {
                MxBuf kn; mxBufInit(&kn);
                mxXpStringValue(context, 1, 1, mxDupN(parts[0], lens[0]), doc, vc, &kn);
                MxBuf kv; mxBufInit(&kv);
                mxXpStringValue(context, 1, 1, mxDupN(parts[1], lens[1]), doc, vc, &kv);
                const wchar_t* kname = kn.p ? kn.p : L"";
                const wchar_t* kval = kv.p ? kv.p : L"";
                for (int ki = 0; ki < g_mxXsltNKeys; ki++) {
                    if (!g_mxXsltKeys[ki].name || _wcsicmp(g_mxXsltKeys[ki].name, kname) != 0) continue;
                    MxNode* root = context;
                    while (root && root->parent) root = root->parent;
                    if (!root) break;
                    MxNodeSet all; mxNsInit(&all);
                    mxCollectDesc(root, &all, 1, 1);
                    for (int ai = 0; ai < all.count; ai++) {
                        MxNode* c = all.items[ai];
                        if (!c || c->ntype != MX_N_ELEMENT) continue;
                        if (mxXsltMatchScore(g_mxXsltKeys[ki].match, c, doc) <= 0) continue;
                        MxBuf uv; mxBufInit(&uv);
                        mxXpStringValue(c, 1, 1, g_mxXsltKeys[ki].use, doc, vc, &uv);
                        if (uv.p && wcscmp(uv.p, kval) == 0) mxNsAdd(out, c, 1);
                        mxBufFree(&uv);
                    }
                    mxNsFree(&all);
                }
                mxBufFree(&kn); mxBufFree(&kv);
            }
            return;
        }
    }

    // union at top level
    int u = mxFindTopOp(expr, len, L"|", 0);
    if (u >= 0) {
        MxNodeSet a; mxNsInit(&a);
        mxXpSelect(context, mxDupN(expr, u), doc, vc, &a);
        MxNodeSet b; mxNsInit(&b);
        mxXpSelect(context, mxDupN(expr + u + 1, len - u - 1), doc, vc, &b);
        for (int i = 0; i < a.count; i++) mxNsAdd(out, a.items[i], 1);
        for (int i = 0; i < b.count; i++) mxNsAdd(out, b.items[i], 1);
        mxNsFree(&a); mxNsFree(&b);
        return;
    }

    MxNodeSet cur; mxNsInit(&cur);
    int i = 0;
    int absolute = 0;
    if (expr[0] == L'/') {
        absolute = 1;
        if (len > 1 && expr[1] == L'/') {
            // //step : descendant-or-self from document
            i = 2;
            MxNode* root = context;
            while (root && root->parent) root = root->parent;
            if (!root) root = context;
            mxNsAdd(&cur, root, 1);
            // mark that next separator is //
            // handled below by starting with a descendant step: we set a flag via axis selection
        } else {
            i = 1;
            MxNode* root = context;
            while (root && root->parent) root = root->parent;
            if (!root) root = context;
            mxNsAdd(&cur, root, 1);
        }
    } else {
        mxNsAdd(&cur, context, 1);
    }

    // If started with "//", prepend a descendant-or-self::node() step
    int pendingDoubleSlash = (absolute && len > 1 && expr[1] == L'/');
    if (pendingDoubleSlash) {
        MxNodeSet desc; mxNsInit(&desc);
        for (int k = 0; k < cur.count; k++) mxCollectDesc(cur.items[k], &desc, 1, 1);
        mxNsFree(&cur);
        cur = desc;
    }

    while (i < len && cur.count > 0) {
        while (i < len && mxIsWs(expr[i])) i++;
        if (i >= len) break;
        int stepStart = i;
        int depth = 0; wchar_t q = 0;
        while (i < len) {
            wchar_t c = expr[i];
            if (q) { if (c == q) q = 0; i++; continue; }
            if (c == L'"' || c == L'\'') { q = c; i++; continue; }
            if (c == L'(' || c == L'[') { depth++; i++; continue; }
            if (c == L')' || c == L']') { if (depth > 0) depth--; i++; continue; }
            if (c == L'/' && depth == 0) break;
            i++;
        }
        int stepLen = i - stepStart;
        int nextDouble = 0;
        if (i < len && expr[i] == L'/') {
            if (i + 1 < len && expr[i + 1] == L'/') { nextDouble = 1; i += 2; }
            else i += 1;
        }
        const wchar_t* st; int stLen;
        mxTrimRange(expr + stepStart, stepLen, &st, &stLen);
        if (stLen <= 0) continue;

        // Parse step: axis, node test, predicates
        int axis = 0; int test = 0; // 0=name,1=star,2=text,3=node,4=comment,5=pi
        const wchar_t* name = NULL; int nlen = 0;
        int p = 0;
        if (stLen >= 2 && st[0] == L'.' && st[1] == L'.') {
            axis = 3; test = 3; p = 2;
        } else if (st[0] == L'.') {
            axis = 2; test = 3; p = 1;
        } else if (st[0] == L'@') {
            axis = 1; p = 1;
        }
        if (axis == 0 && p == 0) {
            // explicit axis::
            const wchar_t* col = NULL;
            for (int k = 0; k + 1 < stLen; k++) if (st[k] == L':' && st[k + 1] == L':') { col = st + k; break; }
            if (col) {
                int alen = (int)(col - st);
                if (alen == 5 && wcsncmp(st, L"child", 5) == 0) axis = 0;
                else if (alen == 9 && wcsncmp(st, L"attribute", 9) == 0) axis = 1;
                else if (alen == 4 && wcsncmp(st, L"self", 4) == 0) axis = 2;
                else if (alen == 6 && wcsncmp(st, L"parent", 6) == 0) axis = 3;
                else if (alen == 10 && wcsncmp(st, L"descendant", 10) == 0) axis = 4;
                else if (alen == 19 && wcsncmp(st, L"descendant-or-self", 19) == 0) axis = 5;
                else if (alen == 8 && wcsncmp(st, L"ancestor", 8) == 0) axis = 6;
                else if (alen == 17 && wcsncmp(st, L"following-sibling", 17) == 0) axis = 7;
                else if (alen == 17 && wcsncmp(st, L"preceding-sibling", 17) == 0) axis = 8;
                else if (alen == 16 && wcsncmp(st, L"ancestor-or-self", 16) == 0) axis = 9;
                else if (alen == 9 && wcsncmp(st, L"following", 9) == 0) axis = 10;
                else if (alen == 9 && wcsncmp(st, L"preceding", 9) == 0) axis = 11;
                else axis = 0;
                p = alen + 2;
            }
        }
        // remaining: node test + predicates
        int qpos = p;
        while (qpos < stLen && st[qpos] != L'[') qpos++;
        const wchar_t* nt; int ntLen;
        mxTrimRange(st + p, qpos - p, &nt, &ntLen);
        if (ntLen >= 2 && nt[ntLen - 1] == L')') {
            const wchar_t* lp = nt;
            int lplen = ntLen;
            while (lplen > 0 && lp[lplen - 1] != L'(') lplen--;
            int fnl = lplen > 0 ? lplen - 1 : 0;
            if (fnl == 4 && _wcsnicmp(nt, L"text", 4) == 0) test = 2;
            else if (fnl == 4 && _wcsnicmp(nt, L"node", 4) == 0) test = 3;
            else if (fnl == 7 && _wcsnicmp(nt, L"comment", 7) == 0) test = 4;
            else if (fnl == 20 && _wcsnicmp(nt, L"processing-instruction", 22) == 0) test = 5;
            else test = 1;
        } else if (ntLen == 1 && nt[0] == L'*') {
            test = 1;
        } else if (ntLen == 0) {
            test = 3;
        } else {
            test = 0; name = nt; nlen = ntLen;
        }
        // predicates
        const wchar_t* preds[8]; int predLens[8]; int npreds = 0;
        int k2 = qpos;
        while (k2 < stLen && npreds < 8) {
            if (st[k2] != L'[') { k2++; continue; }
            int d2 = 0; wchar_t q2 = 0; int ps = k2 + 1;
            int k3 = k2;
            for (; k3 < stLen; k3++) {
                wchar_t c = st[k3];
                if (q2) { if (c == q2) q2 = 0; continue; }
                if (c == L'"' || c == L'\'') { q2 = c; continue; }
                if (c == L'[') d2++;
                else if (c == L']') { d2--; if (d2 == 0) break; }
            }
            if (k3 >= stLen) break;
            preds[npreds] = st + ps;
            predLens[npreds] = k3 - ps;
            npreds++;
            k2 = k3 + 1;
        }
        MxNodeSet next; mxNsInit(&next);
        mxXpApplyStep(&cur, axis, test, name, nlen, preds, predLens, npreds, doc, vc, &next);
        mxNsFree(&cur);
        cur = next;

        if (nextDouble) {
            MxNodeSet desc; mxNsInit(&desc);
            for (int k = 0; k < cur.count; k++) mxCollectDesc(cur.items[k], &desc, 1, 1);
            mxNsFree(&cur);
            cur = desc;
        }
    }

    for (int k = 0; k < cur.count; k++) mxNsAdd(out, cur.items[k], 1);
    mxNsFree(&cur);
}

// ===========================================================================
// Minimal XSLT 1.0 engine (subset)
// ===========================================================================

typedef struct MxXslt {
    MxNode* root;
    MxNode** templates;
    int ntemplates;
    int method;          // 0 = xml, 1 = html, 2 = text
    int omitDecl;
    wchar_t encoding[64];
    MxVarCtx vars;
    MxDoc* doc;
} MxXslt;

static int mxXsltLocalIs(MxNode* n, const wchar_t* local) {
    if (!n || n->ntype != MX_N_ELEMENT || !n->name) return 0;
    const wchar_t* loc = mxLocalName(n->name);
    if (_wcsicmp(loc, local) != 0) return 0;
    const wchar_t* ns = mxNodeNsUri(n);
    if (ns && ns[0] && wcsstr(ns, L"XSL/Transform")) return 1;
    if (_wcsnicmp(n->name, L"xsl:", 4) == 0) return 1;
    if (!ns || !ns[0]) return 1;
    return 0;
}
static int mxXsltIsAnyXsl(MxNode* n) {
    if (!n || n->ntype != MX_N_ELEMENT || !n->name) return 0;
    const wchar_t* ns = mxNodeNsUri(n);
    if (ns && wcsstr(ns, L"XSL/Transform")) return 1;
    if (_wcsnicmp(n->name, L"xsl:", 4) == 0) return 1;
    return 0;
}

static void mxXsltEvalAvt(MxXslt* x, const wchar_t* s, MxNode* node, int pos, int size,
                          MxVarCtx* vc, MxBuf* out) {
    if (!s) return;
    for (const wchar_t* p = s; *p; p++) {
        if (*p == L'{') {
            const wchar_t* end = wcschr(p + 1, L'}');
            if (end) {
                wchar_t* ex = mxDupN(p + 1, (int)(end - p - 1));
                mxXpStringValue(node, pos, size, ex, x->doc, vc, out);
                free(ex);
                p = end;
                continue;
            }
        }
        if (*p == L'}' && p[1] == L'}') { mxBufPutC(out, L'}'); p++; continue; }
        mxBufPutC(out, *p);
    }
}

static int mxXsltMatchScore(const wchar_t* pattern, MxNode* node, MxDoc* doc) {
    if (!pattern || !node) return 0;
    int len = (int)wcslen(pattern);
    const wchar_t* pat; int plen;
    mxTrimRange(pattern, len, &pat, &plen);
    if (plen <= 0) return 0;
    wchar_t* ps = mxDupN(pat, plen);
    int score = 0;
    MxNodeSet ns; mxNsInit(&ns);
    if (wcscmp(ps, L"/") == 0) {
        if (node->ntype == MX_N_DOCUMENT) score = 100;
    } else {
        MxBuf expr; mxBufInit(&expr);
        if (ps[0] == L'/') {
            mxBufPut(&expr, ps);
            score = 60;
        } else {
            mxBufPut(&expr, L"//");
            mxBufPut(&expr, ps);
            score = 20;
            if (wcscmp(ps, L"*") == 0) score = 10;
            else if (wcscmp(ps, L"text()") == 0 || wcscmp(ps, L"node()") == 0) score = 5;
            else if (ps[0] == L'@') score = 15;
            else if (wcsstr(ps, L"//")) score = 40;
        }
        mxXpSelect((MxNode*)doc, expr.p, doc, NULL, &ns);
        if (mxNsContains(&ns, node)) score = (score < 20 && score > 0) ? score : (score ? score : 20);
        else score = 0;
        mxBufFree(&expr);
    }
    mxNsFree(&ns);
    free(ps);
    return score;
}

static MxNode* mxXsltFindTemplate(MxXslt* x, MxNode* node) {
    MxNode* best = NULL;
    int bestScore = 0;
    for (int i = 0; i < x->ntemplates; i++) {
        MxNode* t = x->templates[i];
        MxNode* ma = mxAttrFind(t, L"match");
        if (!ma || !ma->value) continue;
        int sc = mxXsltMatchScore(ma->value, node, x->doc);
        if (sc > bestScore) { bestScore = sc; best = t; }
    }
    return best;
}

static void mxXsltExecKids(MxXslt* x, MxNode* node, int pos, int size,
                           MxNode** kids, int nkids, MxBuf* out, MxVarCtx* vc, MxBuf* attrOut);
static void mxXsltApply(MxXslt* x, MxNodeSet* nodes, const wchar_t* mode, MxBuf* out, MxVarCtx* vc);

static void mxXsltPutText(MxXslt* x, MxBuf* out, const wchar_t* s, int raw) {
    if (!s) return;
    if (raw || x->method == 2) mxBufPut(out, s);
    else mxEscapeText(out, s, 0);
}

// b966: xsl:sort — 对 for-each / apply-templates 的节点集按 xsl:sort 排序（稳定插入排序）
typedef struct MxXsltSortSpec { wchar_t* sel; int numeric; int desc; } MxXsltSortSpec;

static void mxXsltSortNodes(MxXslt* x, MxNodeSet* ns, MxNode* inst, MxNode* ctx, int ctxPos, int ctxSize, MxVarCtx* vc) {
    (void)ctx; (void)ctxPos; (void)ctxSize;
    if (!x || !ns || ns->count < 2 || !inst) return;
    MxXsltSortSpec specs[8];
    int nspec = 0;
    for (int i = 0; i < inst->nkids && nspec < 8; i++) {
        MxNode* ch = inst->kids[i];
        if (!ch || ch->ntype != MX_N_ELEMENT) continue;
        if (!mxXsltIsAnyXsl(ch)) continue;
        const wchar_t* cl = mxLocalName(ch->name ? ch->name : L"");
        if (_wcsicmp(cl, L"sort") != 0) continue;
        MxNode* s = mxAttrFind(ch, L"select");
        MxNode* dt = mxAttrFind(ch, L"data-type");
        MxNode* od = mxAttrFind(ch, L"order");
        specs[nspec].sel = mxDup((s && s->value) ? s->value : L".");
        specs[nspec].numeric = (dt && dt->value && _wcsicmp(dt->value, L"number") == 0);
        specs[nspec].desc = (od && od->value && _wcsicmp(od->value, L"descending") == 0);
        nspec++;
    }
    if (nspec == 0) return;
    int n = ns->count;
    wchar_t*** keys = (wchar_t***)calloc((size_t)n, sizeof(wchar_t**));
    if (!keys) { for (int s = 0; s < nspec; s++) free(specs[s].sel); return; }
    for (int i = 0; i < n; i++) {
        keys[i] = (wchar_t**)calloc((size_t)nspec, sizeof(wchar_t*));
        for (int s = 0; s < nspec; s++) {
            MxBuf kv; mxBufInit(&kv);
            mxXpStringValue(ns->items[i], i + 1, n, specs[s].sel, x->doc, vc, &kv);
            keys[i][s] = kv.p ? kv.p : mxDup(L"");
        }
    }
    for (int i = 1; i < n; i++) {
        MxNode* node = ns->items[i];
        wchar_t** k = keys[i];
        int j = i - 1;
        while (j >= 0) {
            int cmp = 0;
            for (int s = 0; s < nspec; s++) {
                const wchar_t* a = keys[j][s] ? keys[j][s] : L"";
                const wchar_t* b = k[s] ? k[s] : L"";
                if (specs[s].numeric) {
                    double da = mxStrToNum(a), db = mxStrToNum(b);
                    cmp = (da < db) ? -1 : (da > db) ? 1 : 0;
                } else {
                    cmp = wcscmp(a, b);
                }
                if (cmp != 0) { if (specs[s].desc) cmp = -cmp; break; }
            }
            if (cmp <= 0) break;
            ns->items[j + 1] = ns->items[j];
            keys[j + 1] = keys[j];
            j--;
        }
        ns->items[j + 1] = node;
        keys[j + 1] = k;
    }
    for (int i = 0; i < n; i++) {
        for (int s = 0; s < nspec; s++) free(keys[i][s]);
        free(keys[i]);
    }
    free(keys);
    for (int s = 0; s < nspec; s++) free(specs[s].sel);
}

static void mxXsltExecNode(MxXslt* x, MxNode* node, int pos, int size,
                           MxNode* inst, MxBuf* out, MxVarCtx* vc, MxBuf* attrOut) {
    if (!inst) return;
    if (inst->ntype == MX_N_TEXT) {
        mxXsltPutText(x, out, inst->value ? inst->value : L"", 0);
        return;
    }
    if (inst->ntype != MX_N_ELEMENT) return;

    if (mxXsltIsAnyXsl(inst)) {
        const wchar_t* loc = mxLocalName(inst->name ? inst->name : L"");
        if (_wcsicmp(loc, L"value-of") == 0) {
            MxNode* sel = mxAttrFind(inst, L"select");
            MxNode* doe = mxAttrFind(inst, L"disable-output-escaping");
            int raw = doe && doe->value && _wcsicmp(doe->value, L"yes") == 0;
            MxBuf v; mxBufInit(&v);
            mxXpStringValue(node, pos, size, (sel && sel->value) ? sel->value : L".", x->doc, vc, &v);
            mxXsltPutText(x, out, v.p ? v.p : L"", raw);
            mxBufFree(&v);
            return;
        }
        if (_wcsicmp(loc, L"apply-templates") == 0) {
            MxNode* sel = mxAttrFind(inst, L"select");
            MxNodeSet ns; mxNsInit(&ns);
            if (sel && sel->value && sel->value[0]) {
                mxXpSelect(node, sel->value, x->doc, vc, &ns);
            } else {
                for (int i = 0; i < node->nkids; i++) mxNsAdd(&ns, node->kids[i], 1);
            }
            mxXsltSortNodes(x, &ns, inst, node, pos, size, vc);
            mxXsltApply(x, &ns, NULL, out, vc);
            mxNsFree(&ns);
            return;
        }
        if (_wcsicmp(loc, L"for-each") == 0) {
            MxNode* sel = mxAttrFind(inst, L"select");
            if (!sel || !sel->value) return;
            MxNodeSet ns; mxNsInit(&ns);
            mxXpSelect(node, sel->value, x->doc, vc, &ns);
            mxXsltSortNodes(x, &ns, inst, node, pos, size, vc);
            int saveN = vc ? vc->n : 0;
            for (int i = 0; i < ns.count; i++) {
                mxXsltExecKids(x, ns.items[i], i + 1, ns.count, inst->kids, inst->nkids, out, vc, attrOut);
            }
            if (vc) { /* pop loop-local variables */ for (int k = vc->n - 1; k >= saveN; k--) { free(vc->vars[k].name); free(vc->vars[k].val); } vc->n = saveN; }
            mxNsFree(&ns);
            return;
        }
        if (_wcsicmp(loc, L"if") == 0) {
            MxNode* test = mxAttrFind(inst, L"test");
            if (test && test->value) {
                wchar_t* ex = mxDup(test->value);
                if (mxXpEvalBoolAt(node, pos, size, ex, (int)wcslen(ex), x->doc, vc))
                    mxXsltExecKids(x, node, pos, size, inst->kids, inst->nkids, out, vc, attrOut);
                free(ex);
            }
            return;
        }
        if (_wcsicmp(loc, L"choose") == 0) {
            MxNode* other = NULL;
            for (int i = 0; i < inst->nkids; i++) {
                MxNode* ch = inst->kids[i];
                if (!ch || ch->ntype != MX_N_ELEMENT) continue;
                const wchar_t* cl = mxLocalName(ch->name ? ch->name : L"");
                if (_wcsicmp(cl, L"when") == 0) {
                    MxNode* test = mxAttrFind(ch, L"test");
                    if (test && test->value) {
                        wchar_t* ex = mxDup(test->value);
                        int ok = mxXpEvalBoolAt(node, pos, size, ex, (int)wcslen(ex), x->doc, vc);
                        free(ex);
                        if (ok) {
                            mxXsltExecKids(x, node, pos, size, ch->kids, ch->nkids, out, vc, attrOut);
                            return;
                        }
                    }
                } else if (_wcsicmp(cl, L"otherwise") == 0) {
                    other = ch;
                }
            }
            if (other) mxXsltExecKids(x, node, pos, size, other->kids, other->nkids, out, vc, attrOut);
            return;
        }
        if (_wcsicmp(loc, L"text") == 0) {
            for (int i = 0; i < inst->nkids; i++) {
                MxNode* t = inst->kids[i];
                if (t && t->ntype == MX_N_TEXT) mxXsltPutText(x, out, t->value ? t->value : L"", 1);
            }
            return;
        }
        if (_wcsicmp(loc, L"attribute") == 0) {
            MxNode* nm = mxAttrFind(inst, L"name");
            if (!nm || !nm->value) return;
            MxBuf nb, vb; mxBufInit(&nb); mxBufInit(&vb);
            mxXsltEvalAvt(x, nm->value, node, pos, size, vc, &nb);
            mxXsltExecKids(x, node, pos, size, inst->kids, inst->nkids, &vb, vc, NULL);
            if (attrOut) {
                mxBufPutC(attrOut, L' ');
                mxBufPut(attrOut, nb.p ? nb.p : L"");
                mxBufPut(attrOut, L"=\"");
                mxEscapeText(attrOut, vb.p ? vb.p : L"", 1);
                mxBufPutC(attrOut, L'"');
            }
            mxBufFree(&nb); mxBufFree(&vb);
            return;
        }
        if (_wcsicmp(loc, L"element") == 0) {
            MxNode* nm = mxAttrFind(inst, L"name");
            if (!nm || !nm->value) return;
            MxBuf nb; mxBufInit(&nb);
            mxXsltEvalAvt(x, nm->value, node, pos, size, vc, &nb);
            MxBuf attrs, content; mxBufInit(&attrs); mxBufInit(&content);
            mxXsltExecKids(x, node, pos, size, inst->kids, inst->nkids, &content, vc, &attrs);
            mxBufPutC(out, L'<');
            mxBufPut(out, nb.p ? nb.p : L"");
            if (attrs.p) mxBufPut(out, attrs.p);
            if (content.len > 0) {
                mxBufPutC(out, L'>');
                mxBufPutN(out, content.p, content.len);
                mxBufPut(out, L"</");
                mxBufPut(out, nb.p ? nb.p : L"");
                mxBufPutC(out, L'>');
            } else {
                mxBufPut(out, x->method == 1 ? L">" : L"/>");
            }
            mxBufFree(&nb); mxBufFree(&attrs); mxBufFree(&content);
            return;
        }
        if (_wcsicmp(loc, L"copy") == 0) {
            if (node->ntype == MX_N_ELEMENT) {
                mxBufPutC(out, L'<');
                mxBufPut(out, node->name ? node->name : L"");
                for (int i = 0; i < node->nattrs; i++) {
                    MxNode* a = node->attrs[i];
                    mxBufPutC(out, L' ');
                    mxBufPut(out, a->name ? a->name : L"");
                    mxBufPut(out, L"=\"");
                    mxEscapeText(out, a->value ? a->value : L"", 1);
                    mxBufPutC(out, L'"');
                }
                MxBuf content; mxBufInit(&content);
                mxXsltExecKids(x, node, pos, size, inst->kids, inst->nkids, &content, vc, NULL);
                if (content.len > 0) {
                    mxBufPutC(out, L'>');
                    mxBufPutN(out, content.p, content.len);
                    mxBufPut(out, L"</");
                    mxBufPut(out, node->name ? node->name : L"");
                    mxBufPutC(out, L'>');
                } else {
                    mxBufPut(out, L"/>");
                }
                mxBufFree(&content);
            } else if (node->ntype == MX_N_TEXT || node->ntype == MX_N_CDATA || node->ntype == MX_N_ATTR) {
                mxXsltPutText(x, out, node->value ? node->value : L"", 0);
            }
            return;
        }
        if (_wcsicmp(loc, L"copy-of") == 0) {
            MxNode* sel = mxAttrFind(inst, L"select");
            if (sel && sel->value) {
                MxNodeSet ns; mxNsInit(&ns);
                mxXpSelect(node, sel->value, x->doc, vc, &ns);
                for (int i = 0; i < ns.count; i++) {
                    if (ns.items[i]->ntype == MX_N_ATTR) {
                        mxEscapeText(out, ns.items[i]->value ? ns.items[i]->value : L"", 0);
                    } else {
                        mxSerialize(ns.items[i], out);
                    }
                }
                mxNsFree(&ns);
            }
            return;
        }
        if (_wcsicmp(loc, L"comment") == 0) {
            MxBuf v; mxBufInit(&v);
            mxXsltExecKids(x, node, pos, size, inst->kids, inst->nkids, &v, vc, NULL);
            mxBufPut(out, L"<!--");
            if (v.p) mxBufPut(out, v.p);
            mxBufPut(out, L"-->");
            mxBufFree(&v);
            return;
        }
        if (_wcsicmp(loc, L"processing-instruction") == 0) {
            MxNode* nm = mxAttrFind(inst, L"name");
            MxBuf v; mxBufInit(&v);
            mxXsltExecKids(x, node, pos, size, inst->kids, inst->nkids, &v, vc, NULL);
            mxBufPut(out, L"<?");
            mxBufPut(out, (nm && nm->value) ? nm->value : L"pi");
            if (v.p && v.p[0]) { mxBufPutC(out, L' '); mxBufPut(out, v.p); }
            mxBufPut(out, L"?>");
            mxBufFree(&v);
            return;
        }
        if (_wcsicmp(loc, L"variable") == 0) {
            MxNode* nm = mxAttrFind(inst, L"name");
            if (nm && nm->value && vc) {
                MxNode* sel = mxAttrFind(inst, L"select");
                MxBuf v; mxBufInit(&v);
                if (sel && sel->value) mxXpStringValue(node, pos, size, sel->value, x->doc, vc, &v);
                else mxXsltExecKids(x, node, pos, size, inst->kids, inst->nkids, &v, vc, NULL);
                mxVarSet(vc, nm->value, v.p ? v.p : L"");
                mxBufFree(&v);
            }
            return;
        }
        if (_wcsicmp(loc, L"call-template") == 0) {
            MxNode* nm = mxAttrFind(inst, L"name");
            if (!nm || !nm->value) return;
            for (int i = 0; i < x->ntemplates; i++) {
                MxNode* t = x->templates[i];
                MxNode* tname = mxAttrFind(t, L"name");
                if (tname && tname->value && wcscmp(tname->value, nm->value) == 0) {
                    int saveN = vc ? vc->n : 0;
                    // with-param children
                    for (int k = 0; k < inst->nkids; k++) {
                        MxNode* wp = inst->kids[k];
                        if (!wp || wp->ntype != MX_N_ELEMENT) continue;
                        if (_wcsicmp(mxLocalName(wp->name ? wp->name : L""), L"with-param") != 0) continue;
                        MxNode* pn = mxAttrFind(wp, L"name");
                        if (!pn || !pn->value || !vc) continue;
                        MxNode* psel = mxAttrFind(wp, L"select");
                        MxBuf v; mxBufInit(&v);
                        if (psel && psel->value) mxXpStringValue(node, pos, size, psel->value, x->doc, vc, &v);
                        else mxXsltExecKids(x, node, pos, size, wp->kids, wp->nkids, &v, vc, NULL);
                        mxVarSet(vc, pn->value, v.p ? v.p : L"");
                        mxBufFree(&v);
                    }
                    mxXsltExecKids(x, node, pos, size, t->kids, t->nkids, out, vc, NULL);
                    if (vc) { for (int k = vc->n - 1; k >= saveN; k--) { free(vc->vars[k].name); free(vc->vars[k].val); } vc->n = saveN; }
                    return;
                }
            }
            return;
        }
        if (_wcsicmp(loc, L"number") == 0) {
            MxNode* val = mxAttrFind(inst, L"value");
            MxBuf v; mxBufInit(&v);
            if (val && val->value) mxXpStringValue(node, pos, size, val->value, x->doc, vc, &v);
            else mxNumToStr((double)pos, &v);
            mxBufPut(out, v.p ? v.p : L"");
            mxBufFree(&v);
            return;
        }
        if (_wcsicmp(loc, L"param") == 0 || _wcsicmp(loc, L"sort") == 0 ||
            _wcsicmp(loc, L"with-param") == 0 || _wcsicmp(loc, L"message") == 0 ||
            _wcsicmp(loc, L"fallback") == 0 || _wcsicmp(loc, L"decimal-format") == 0 ||
            _wcsicmp(loc, L"namespace-alias") == 0 || _wcsicmp(loc, L"key") == 0 ||
            _wcsicmp(loc, L"output") == 0 || _wcsicmp(loc, L"strip-space") == 0 ||
            _wcsicmp(loc, L"preserve-space") == 0 || _wcsicmp(loc, L"include") == 0 ||
            _wcsicmp(loc, L"import") == 0) {
            return;
        }
        // unknown xsl: instruction -> execute children
        mxXsltExecKids(x, node, pos, size, inst->kids, inst->nkids, out, vc, attrOut);
        return;
    }

    // literal result element
    MxBuf attrs, content;
    mxBufInit(&attrs); mxBufInit(&content);
    // literal attributes with AVT
    for (int i = 0; i < inst->nattrs; i++) {
        MxNode* a = inst->attrs[i];
        if (!a || !a->name) continue;
        if (_wcsnicmp(a->name, L"xmlns", 5) == 0) {
            // skip xsl namespace declaration; copy others
            if (a->value && wcsstr(a->value, L"XSL/Transform")) continue;
            if (_wcsicmp(a->name, L"xmlns:xsl") == 0) continue;
            mxBufPutC(&attrs, L' ');
            mxBufPut(&attrs, a->name);
            mxBufPut(&attrs, L"=\"");
            mxEscapeText(&attrs, a->value ? a->value : L"", 1);
            mxBufPutC(&attrs, L'"');
            continue;
        }
        mxBufPutC(&attrs, L' ');
        mxBufPut(&attrs, a->name);
        mxBufPut(&attrs, L"=\"");
        MxBuf av; mxBufInit(&av);
        mxXsltEvalAvt(x, a->value ? a->value : L"", node, pos, size, vc, &av);
        mxEscapeText(&attrs, av.p ? av.p : L"", 1);
        mxBufPutC(&attrs, L'"');
        mxBufFree(&av);
    }
    // children (xsl:attribute may append to attrs)
    int contentStart = content.len;
    mxXsltExecKids(x, node, pos, size, inst->kids, inst->nkids, &content, vc, &attrs);

    mxBufPutC(out, L'<');
    mxBufPut(out, inst->name ? inst->name : L"");
    if (attrs.len > 0) mxBufPutN(out, attrs.p, attrs.len);
    int hasContent = (content.len > contentStart);
    if (hasContent) {
        mxBufPutC(out, L'>');
        mxBufPutN(out, content.p + contentStart, content.len - contentStart);
        mxBufPut(out, L"</");
        mxBufPut(out, inst->name ? inst->name : L"");
        mxBufPutC(out, L'>');
    } else if (x->method == 1) {
        mxBufPutC(out, L'>');
    } else {
        mxBufPut(out, L"/>");
    }
    mxBufFree(&attrs); mxBufFree(&content);
}

static void mxXsltExecKids(MxXslt* x, MxNode* node, int pos, int size,
                           MxNode** kids, int nkids, MxBuf* out, MxVarCtx* vc, MxBuf* attrOut) {
    for (int i = 0; i < nkids; i++) {
        mxXsltExecNode(x, node, pos, size, kids[i], out, vc, attrOut);
    }
}

static void mxXsltApply(MxXslt* x, MxNodeSet* nodes, const wchar_t* mode, MxBuf* out, MxVarCtx* vc) {
    (void)mode;
    for (int i = 0; i < nodes->count; i++) {
        MxNode* n = nodes->items[i];
        MxNode* tpl = mxXsltFindTemplate(x, n);
        if (tpl) {
            int saveN = vc ? vc->n : 0;
            mxXsltExecKids(x, n, i + 1, nodes->count, tpl->kids, tpl->nkids, out, vc, NULL);
            if (vc) { for (int k = vc->n - 1; k >= saveN; k--) { free(vc->vars[k].name); free(vc->vars[k].val); } vc->n = saveN; }
        } else {
            // default template rules
            if (n->ntype == MX_N_DOCUMENT || n->ntype == MX_N_ELEMENT) {
                MxNodeSet kids; mxNsInit(&kids);
                for (int k = 0; k < n->nkids; k++) mxNsAdd(&kids, n->kids[k], 1);
                mxXsltApply(x, &kids, NULL, out, vc);
                mxNsFree(&kids);
            } else if (n->ntype == MX_N_TEXT || n->ntype == MX_N_CDATA || n->ntype == MX_N_ATTR) {
                mxXsltPutText(x, out, n->value ? n->value : L"", 0);
            }
        }
    }
}

// Run a stylesheet over a source node, returning the transform result string.
static wchar_t* mxTransformAlloc(MxNode* source, MxNode* stylesheet) {
    if (!source || !stylesheet) return NULL;
    MxNode* xroot = stylesheet;
    if (xroot->ntype == MX_N_DOCUMENT) {
        xroot = NULL;
        for (int i = 0; i < stylesheet->nkids; i++)
            if (stylesheet->kids[i]->ntype == MX_N_ELEMENT) { xroot = stylesheet->kids[i]; break; }
    }
    if (!xroot || xroot->ntype != MX_N_ELEMENT) return NULL;
    MxDoc* doc = mxDocOfNode(source);
    MxDoc* xdoc = mxDocOfNode(stylesheet);
    if (!xdoc) xdoc = doc;

    MxXslt x;
    memset(&x, 0, sizeof(x));
    x.root = xroot;
    x.doc = doc ? doc : xdoc;
    x.method = 0;
    x.omitDecl = 0;
    wcscpy(x.encoding, L"UTF-16");
    x.templates = (MxNode**)calloc(256, sizeof(MxNode*));

    for (int i = 0; i < g_mxXsltNKeys; i++) {
        free(g_mxXsltKeys[i].name); free(g_mxXsltKeys[i].match); free(g_mxXsltKeys[i].use);
    }
    g_mxXsltNKeys = 0;

    for (int i = 0; i < xroot->nkids; i++) {
        MxNode* ch = xroot->kids[i];
        if (!ch || ch->ntype != MX_N_ELEMENT) continue;
        const wchar_t* cl = mxLocalName(ch->name ? ch->name : L"");
        if (_wcsicmp(cl, L"template") == 0 && x.ntemplates < 256) {
            x.templates[x.ntemplates++] = ch;
        } else if (_wcsicmp(cl, L"key") == 0) {
            MxNode* kn = mxAttrFind(ch, L"name");
            MxNode* km = mxAttrFind(ch, L"match");
            MxNode* ku = mxAttrFind(ch, L"use");
            if (kn && kn->value && km && km->value && ku && ku->value && g_mxXsltNKeys < 32) {
                g_mxXsltKeys[g_mxXsltNKeys].name = mxDup(kn->value);
                g_mxXsltKeys[g_mxXsltNKeys].match = mxDup(km->value);
                g_mxXsltKeys[g_mxXsltNKeys].use = mxDup(ku->value);
                g_mxXsltNKeys++;
            }
        } else if (_wcsicmp(cl, L"output") == 0) {
            MxNode* m = mxAttrFind(ch, L"method");
            if (m && m->value) {
                if (_wcsicmp(m->value, L"html") == 0) x.method = 1;
                else if (_wcsicmp(m->value, L"text") == 0) x.method = 2;
                else x.method = 0;
            }
            MxNode* od = mxAttrFind(ch, L"omit-xml-declaration");
            if (od && od->value && _wcsicmp(od->value, L"yes") == 0) x.omitDecl = 1;
            MxNode* en = mxAttrFind(ch, L"encoding");
            if (en && en->value) { wcsncpy(x.encoding, en->value, 63); x.encoding[63] = 0; }
        } else if (_wcsicmp(cl, L"variable") == 0) {
            MxNode* nm = mxAttrFind(ch, L"name");
            if (nm && nm->value) {
                MxNode* sel = mxAttrFind(ch, L"select");
                MxBuf v; mxBufInit(&v);
                if (sel && sel->value) mxXpStringValue((MxNode*)x.doc, 1, 1, sel->value, x.doc, NULL, &v);
                else mxXsltExecKids(&x, (MxNode*)x.doc, 1, 1, ch->kids, ch->nkids, &v, NULL, NULL);
                mxVarSet(&x.vars, nm->value, v.p ? v.p : L"");
                mxBufFree(&v);
            }
        }
    }

    // b966: xsl:include / xsl:import — 把外部样式表的 xsl:template 并入本表
    MxDoc* incDocs[8]; int nIncDocs = 0;
    for (int pass = 0; pass < 2; pass++) {
        for (int i = 0; i < xroot->nkids; i++) {
            MxNode* ch = xroot->kids[i];
            if (!ch || ch->ntype != MX_N_ELEMENT) continue;
            const wchar_t* cl = mxLocalName(ch->name ? ch->name : L"");
            int isInc = (_wcsicmp(cl, L"include") == 0);
            int isImp = (_wcsicmp(cl, L"import") == 0);
            if (!isInc && !isImp) continue;
            if ((pass == 0) != isInc) continue;
            MxNode* href = mxAttrFind(ch, L"href");
            if (!href || !href->value || !href->value[0]) continue;
            wchar_t* text = NULL;
            if (mxStarts(href->value, L"http://") || mxStarts(href->value, L"https://")) {
                text = mxFetchUrlText(href->value);
            } else {
                wchar_t full[1024];
                if (xdoc && xdoc->url && xdoc->url[0]) {
                    const wchar_t* bs = wcsrchr(xdoc->url, L'\\');
                    const wchar_t* fs = wcsrchr(xdoc->url, L'/');
                    const wchar_t* sep = (fs > bs) ? fs : bs;
                    if (sep) {
                        int dlen = (int)(sep - xdoc->url);
                        if (dlen > 900) dlen = 900;
                        wmemcpy(full, xdoc->url, (size_t)dlen);
                        full[dlen] = 0;
                        wcscat(full, L"\\");
                        wcsncat(full, href->value, 1000 - wcslen(full));
                    } else {
                        wcsncpy(full, href->value, 1023); full[1023] = 0;
                    }
                } else {
                    wcsncpy(full, href->value, 1023); full[1023] = 0;
                }
                text = mxReadFileText(full, NULL);
            }
            if (!text) continue;
            MxDoc* idoc = mxNewDoc();
            if (idoc) {
                if (mxParseIntoDoc(idoc, text) && nIncDocs < 8) {
                    MxNode* iroot = NULL;
                    for (int k = 0; k < ((MxNode*)idoc)->nkids; k++)
                        if (((MxNode*)idoc)->kids[k]->ntype == MX_N_ELEMENT) { iroot = ((MxNode*)idoc)->kids[k]; break; }
                    if (iroot) {
                        for (int k = 0; k < iroot->nkids && x.ntemplates < 256; k++) {
                            MxNode* ic = iroot->kids[k];
                            if (!ic || ic->ntype != MX_N_ELEMENT) continue;
                            const wchar_t* icl = mxLocalName(ic->name ? ic->name : L"");
                            if (_wcsicmp(icl, L"template") == 0) x.templates[x.ntemplates++] = ic;
                        }
                        incDocs[nIncDocs++] = idoc;
                        idoc = NULL;
                    }
                }
                if (idoc) mxRelease((MxObj*)idoc);
            }
            free(text);
        }
    }

    MxBuf out; mxBufInit(&out);
    // find root template: "/" match first, else apply templates from document
    MxNode* rootTpl = NULL;
    for (int i = 0; i < x.ntemplates; i++) {
        MxNode* ma = mxAttrFind(x.templates[i], L"match");
        if (ma && ma->value) {
            const wchar_t* p = ma->value;
            while (*p && mxIsWs(*p)) p++;
            if (p[0] == L'/' && (p[1] == 0 || mxIsWs(p[1]))) { rootTpl = x.templates[i]; break; }
        }
    }
    if (rootTpl) {
        MxNode* docNode = doc ? (MxNode*)doc : source;
        mxXsltExecKids(&x, docNode, 1, 1, rootTpl->kids, rootTpl->nkids, &out, &x.vars, NULL);
    } else {
        MxNodeSet ns; mxNsInit(&ns);
        mxNsAdd(&ns, doc ? (MxNode*)doc : source, 1);
        mxXsltApply(&x, &ns, NULL, &out, &x.vars);
        mxNsFree(&ns);
    }

    MxBuf final; mxBufInit(&final);
    if (x.method == 0 && !x.omitDecl) {
        mxBufPut(&final, L"<?xml version=\"1.0\" encoding=\"");
        mxBufPut(&final, x.encoding[0] ? x.encoding : L"UTF-16");
        mxBufPut(&final, L"\"?>\r\n");
    }
    if (out.p) mxBufPutN(&final, out.p, out.len);
    mxBufFree(&out);
    mxVarCtxClear(&x.vars);
    free(x.templates);
    for (int i = 0; i < nIncDocs; i++) mxRelease((MxObj*)incDocs[i]);
    return final.p ? final.p : mxDup(L"");
}

// ===========================================================================
// Secondary objects: NodeList / AttrMap / ParseError / Selection / Schema /
// Implementation / Enum / Writer
// ===========================================================================

typedef struct MxNodeList {
    MxObj base;
    MxNode** items;
    int count, cap;
    int cursor;
    wchar_t* expr;
    MxNode* context;
    int isSelection;
} MxNodeList;

typedef struct MxAttrMap {
    MxObj base;
    MxNode* elem;   // strong ref (edge held by map)
    int cursor;
} MxAttrMap;

typedef struct MxParseErr {
    MxObj base;
    MxDoc* doc;     // weak (registry checked)
    int errorCode;
    int line, linepos, filepos;
    wchar_t* url;
    wchar_t* reason;
    wchar_t* srcText;
    wchar_t* errorXPath;
    wchar_t* params[8];
    int nparams;
} MxParseErr;

typedef struct MxErrCol {
    MxObj base;
    MxDoc* doc;     // weak
    int cursor;
} MxErrCol;

typedef struct MxSchema {
    MxObj base;
    int validateOnLoad;
    struct MxSchemaEntry { wchar_t* ns; MxNode* node; } entries[64];
    int count;
    void* declHandler;   // b972: IMXSchemaDeclHandler sink (IDispatch*, AddRef held)
} MxSchema;

// b971: ISchema* object model — wraps an XSD declaration node inside a registered schema.
typedef struct MxSchemaObj {
    MxObj base;
    MxSchema* owner;   // ref held (persistent child; pins the schema doc)
    MxNode* node;      // XSD node (ref held) or NULL for built-in types
    int somType;       // SOMITEM_* value
    wchar_t* name;     // override name (built-in types) or NULL
} MxSchemaObj;

typedef struct MxSchemaColl {
    MxObj base;
    MxObj* owner;      // ref held (MxSchema)
    MxNode** nodes;    // item collection nodes
    int* somTypes;     // parallel SOMITEM_* per node
    wchar_t** strs;    // string collection
    int count;
    int strMode;
} MxSchemaColl;

typedef struct MxImpl {
    MxObj base;
    MxDoc* doc;     // weak
} MxImpl;

typedef struct MxWriter {
    MxObj base;
    MxBuf buf;
    int indent, standalone, omitDecl, bom, disableEsc;
    wchar_t* encoding;
    wchar_t* version;
    int openTag;    // currently inside an element start tag (attributes allowed)
} MxWriter;

typedef struct MxEnum {
    IEnumVARIANTVtbl* lpVtbl;
    LONG ref;
    VARIANT* items;
    int count, pos;
} MxEnum;

typedef struct MxLegColl {
    MxObj base;
    MxNode* parent;   // ref held
    int attrMode;     // 0 = children, 1 = attributes
} MxLegColl;

typedef struct MxLegAttr {
    MxObj base;
    wchar_t* name;
    wchar_t* value;
} MxLegAttr;

#define MX_NS_MAX_DEPTH 64
typedef struct MxNsEntry { wchar_t* prefix; wchar_t* uri; } MxNsEntry;
typedef struct MxNsFrame { MxNsEntry* entries; int count, cap; } MxNsFrame;
typedef struct MxNsMgr {
    MxObj base;
    int allowOverride;
    MxNsFrame frames[MX_NS_MAX_DEPTH];
    int depth;
} MxNsMgr;
typedef struct MxNsPrefix {
    MxObj base;
    wchar_t** items;
    int count;
} MxNsPrefix;

typedef struct MxXmlParser {
    MxObj base;
    MxDoc* doc;        // owned (kind MX_K_DOC)
    wchar_t* srcText;
    wchar_t* charset;
    int readyState;
    int line, linepos, filepos;
    int errorCode;
    wchar_t* reason;
} MxXmlParser;

// b969: DSOControl (IDSOControl: XMLDocument / JavaDSOCompatible / readyState)
typedef struct MxDso {
    MxObj base;
    MxObj* xmlDoc;     // native DOMDocument (kind MX_K_DOC) or NULL; ref held
    int javaCompatible;
} MxDso;

// b970: native SAX objects.  SAXXMLReader drives an IDispatch content handler (the C3
// class COM wrapper for `Implements MSXML2.IVBSAXContentHandler`): it invokes the
// IVBSAXContentHandler members by their real DISPIDs (1323..1332) with a name fallback.
typedef struct MxSaxAttr {
    wchar_t* uri;
    wchar_t* local;
    wchar_t* qname;
    wchar_t* type;
    wchar_t* value;
} MxSaxAttr;
typedef struct MxSaxAttrs {
    MxObj base;
    MxSaxAttr* items;
    int count, cap;
} MxSaxAttrs;
typedef struct MxSaxLoc {
    MxObj base;
    int line, col;
    wchar_t* publicId;
    wchar_t* systemId;
} MxSaxLoc;
typedef struct MxSaxReader {
    MxObj base;
    void* contentHandler;   // IDispatch* (AddRef held)
    void* dtdHandler;
    void* errorHandler;
    void* entityResolver;
    void* lexicalHandler;   // b972: IVBSAXLexicalHandler (putProperty "lexical-handler")
    void* declHandler;      // b972: IVBSAXDeclHandler (putProperty "declaration-handler")
    wchar_t* baseURL;
    wchar_t* secureBaseURL;
    int aborted;
} MxSaxReader;

static void mxFreeXslObj(MxObj* o);
static void mxFreeXhrObj(MxObj* o);

static void mxFreeOtherObj(MxObj* o) {
    if (!o) return;
    switch (o->kind) {
    case MX_K_NODELIST:
    case MX_K_SELECTION: {
        MxNodeList* l = (MxNodeList*)o;
        for (int i = 0; i < l->count; i++) if (l->items[i]) mxRelease((MxObj*)l->items[i]);
        free(l->items);
        free(l->expr);
        if (l->context) mxRelease((MxObj*)l->context);
        free(l);
        break;
    }
    case MX_K_ATTRMAP: {
        MxAttrMap* m = (MxAttrMap*)o;
        if (m->elem) mxRelease((MxObj*)m->elem);
        free(m);
        break;
    }
    case MX_K_PARSEERR: {
        MxParseErr* e = (MxParseErr*)o;
        free(e->url); free(e->reason); free(e->srcText); free(e->errorXPath);
        for (int i = 0; i < e->nparams; i++) free(e->params[i]);
        free(e);
        break;
    }
    case MX_K_ERRCOL:
        free(o);
        break;
    case MX_K_SCHEMA: {
        MxSchema* s = (MxSchema*)o;
        for (int i = 0; i < s->count; i++) {
            free(s->entries[i].ns);
            if (s->entries[i].node) mxRelease((MxObj*)s->entries[i].node);
        }
        if (s->declHandler) { IUnknown* u = (IUnknown*)s->declHandler; s->declHandler = NULL; u->lpVtbl->Release(u); }
        free(s);
        break;
    }
    case MX_K_SCHEMAOBJ: {
        MxSchemaObj* so = (MxSchemaObj*)o;
        if (so->owner) mxRelease((MxObj*)so->owner);
        if (so->node) mxRelease((MxObj*)so->node);
        free(so->name);
        free(so);
        break;
    }
    case MX_K_SCHEMAICOLL:
    case MX_K_SCHEMASTRCOLL: {
        MxSchemaColl* c = (MxSchemaColl*)o;
        if (c->owner) mxRelease(c->owner);
        free(c->nodes);
        free(c->somTypes);
        if (c->strs) {
            for (int i = 0; i < c->count; i++) free(c->strs[i]);
            free(c->strs);
        }
        free(c);
        break;
    }
    case MX_K_IMPL:
        free(o);
        break;
    case MX_K_WRITER: {
        MxWriter* w = (MxWriter*)o;
        mxBufFree(&w->buf);
        free(w->encoding);
        free(w->version);
        free(w);
        break;
    }
    case MX_K_XSLTPL:
    case MX_K_XSLPROC:
        mxFreeXslObj(o);
        break;
    case MX_K_XHR:
        mxFreeXhrObj(o);
        break;
    case MX_K_LEGCOLL: {
        MxLegColl* c = (MxLegColl*)o;
        if (c->parent) mxRelease((MxObj*)c->parent);
        free(c);
        break;
    }
    case MX_K_LEGATTR: {
        MxLegAttr* a = (MxLegAttr*)o;
        free(a->name);
        free(a->value);
        free(a);
        break;
    }
    case MX_K_NSMGR: {
        MxNsMgr* m = (MxNsMgr*)o;
        for (int i = 0; i < m->depth; i++) {
            for (int j = 0; j < m->frames[i].count; j++) {
                free(m->frames[i].entries[j].prefix);
                free(m->frames[i].entries[j].uri);
            }
            free(m->frames[i].entries);
        }
        free(m);
        break;
    }
    case MX_K_NSPREFIX: {
        MxNsPrefix* p = (MxNsPrefix*)o;
        for (int i = 0; i < p->count; i++) free(p->items[i]);
        free(p->items);
        free(p);
        break;
    }
    case MX_K_XMLPARSER: {
        MxXmlParser* xp = (MxXmlParser*)o;
        if (xp->doc) mxRelease((MxObj*)xp->doc);
        free(xp->srcText);
        free(xp->charset);
        free(xp->reason);
        free(xp);
        break;
    }
    case MX_K_DSO: {
        MxDso* ds = (MxDso*)o;
        if (ds->xmlDoc) mxRelease(ds->xmlDoc);
        free(ds);
        break;
    }
    case MX_K_SAXREADER: {
        MxSaxReader* r = (MxSaxReader*)o;
        if (r->contentHandler) { IUnknown* u = (IUnknown*)r->contentHandler; r->contentHandler = NULL; u->lpVtbl->Release(u); }
        if (r->dtdHandler) { IUnknown* u = (IUnknown*)r->dtdHandler; r->dtdHandler = NULL; u->lpVtbl->Release(u); }
        if (r->errorHandler) { IUnknown* u = (IUnknown*)r->errorHandler; r->errorHandler = NULL; u->lpVtbl->Release(u); }
        if (r->entityResolver) { IUnknown* u = (IUnknown*)r->entityResolver; r->entityResolver = NULL; u->lpVtbl->Release(u); }
        if (r->lexicalHandler) { IUnknown* u = (IUnknown*)r->lexicalHandler; r->lexicalHandler = NULL; u->lpVtbl->Release(u); }
        if (r->declHandler) { IUnknown* u = (IUnknown*)r->declHandler; r->declHandler = NULL; u->lpVtbl->Release(u); }
        free(r->baseURL);
        free(r->secureBaseURL);
        free(r);
        break;
    }
    case MX_K_SAXATTRS: {
        MxSaxAttrs* a = (MxSaxAttrs*)o;
        for (int i = 0; i < a->count; i++) {
            free(a->items[i].uri); free(a->items[i].local); free(a->items[i].qname);
            free(a->items[i].type); free(a->items[i].value);
        }
        free(a->items);
        free(a);
        break;
    }
    case MX_K_SAXLOC: {
        MxSaxLoc* l = (MxSaxLoc*)o;
        free(l->publicId); free(l->systemId);
        free(l);
        break;
    }
    default:
        free(o);
        break;
    }
}

static MxObj* mxNewObj(int kind, size_t size) {
    MxObj* o = (MxObj*)calloc(1, size);
    if (!o) return NULL;
    o->lpVtbl = &g_mxVtbl;
    o->ref = 1;
    o->kind = kind;
    return o;
}
static MxObj* mxNewPersistent(int kind, size_t size, MxObj* owner) {
    MxObj* o = mxNewObj(kind, size);
    if (o) { o->persistent = 1; o->owner = owner; }
    return o;
}

static MxNodeList* mxNewNodeList(MxDoc* doc) {
    MxNodeList* l = (MxNodeList*)mxNewObj(MX_K_NODELIST, sizeof(MxNodeList));
    (void)doc;
    return l;
}
static void mxListPush(MxNodeList* l, MxNode* n) {
    if (!l || !n) return;
    if (l->count >= l->cap) {
        int nc = l->cap ? l->cap * 2 : 8;
        MxNode** ni = (MxNode**)realloc(l->items, (size_t)nc * sizeof(MxNode*));
        if (!ni) return;
        l->items = ni; l->cap = nc;
    }
    mxAddRef((MxObj*)n);
    l->items[l->count++] = n;
}
static MxNodeList* mxNodeListFromSet(MxNodeSet* s, MxDoc* doc) {
    MxNodeList* l = mxNewNodeList(doc);
    if (!l) return NULL;
    for (int i = 0; i < s->count; i++) mxListPush(l, s->items[i]);
    return l;
}

static MxAttrMap* mxNewAttrMap(MxNode* elem) {
    MxAttrMap* m = (MxAttrMap*)mxNewObj(MX_K_ATTRMAP, sizeof(MxAttrMap));
    if (!m) return NULL;
    m->elem = elem;
    if (elem) mxAddRef((MxObj*)elem);
    return m;
}

// --- ParseError ---
static MxParseErr* mxDocEnsureParseErr(MxDoc* d) {
    if (!d) return NULL;
    if (d->parseError) return (MxParseErr*)d->parseError;
    MxParseErr* e = (MxParseErr*)mxNewPersistent(MX_K_PARSEERR, sizeof(MxParseErr), (MxObj*)d);
    if (!e) return NULL;
    e->doc = d;
    e->url = mxDup(L"");
    e->reason = mxDup(L"");
    e->srcText = mxDup(L"");
    e->errorXPath = mxDup(L"");
    d->parseError = (MxObj*)e;
    return e;
}
void mxDocSetParseError(MxDoc* d, int code, const wchar_t* reason, const wchar_t* url,
                        const wchar_t* src, int line, int col, int filepos) {
    MxParseErr* e = mxDocEnsureParseErr(d);
    if (!e) return;
    e->errorCode = code;
    e->line = line;
    e->linepos = col;
    e->filepos = filepos;
    mxSetStr(&e->url, url ? url : L"");
    mxSetStr(&e->reason, reason ? reason : L"");
    mxSetStr(&e->srcText, src ? src : L"");
    mxSetStr(&e->errorXPath, L"");
    for (int i = 0; i < e->nparams; i++) { free(e->params[i]); e->params[i] = NULL; }
    e->nparams = 0;
}

static MxErrCol* mxDocEnsureErrCol(MxDoc* d) {
    if (!d) return NULL;
    if (d->parseErrCol) return (MxErrCol*)d->parseErrCol;
    MxErrCol* c = (MxErrCol*)mxNewPersistent(MX_K_ERRCOL, sizeof(MxErrCol), (MxObj*)d);
    if (!c) return NULL;
    c->doc = d;
    d->parseErrCol = (MxObj*)c;
    return c;
}

static MxSchema* mxDocEnsureSchema(MxDoc* d, int which) {
    if (!d) return NULL;
    MxObj** slot = (which == 0) ? &d->namespaces : &d->schemas;
    if (*slot) return (MxSchema*)*slot;
    MxSchema* s = (MxSchema*)mxNewPersistent(MX_K_SCHEMA, sizeof(MxSchema), (MxObj*)d);
    if (!s) return NULL;
    s->validateOnLoad = 1;
    *slot = (MxObj*)s;
    return s;
}

static MxImpl* mxDocEnsureImpl(MxDoc* d) {
    if (!d) return NULL;
    if (d->implObj) return (MxImpl*)d->implObj;
    MxImpl* im = (MxImpl*)mxNewPersistent(MX_K_IMPL, sizeof(MxImpl), (MxObj*)d);
    if (!im) return NULL;
    im->doc = d;
    d->implObj = (MxObj*)im;
    return im;
}

// --- IEnumVARIANT over VARIANT array ---
static void mxEnumDestroy(MxEnum* e) {
    if (!e) return;
    for (int i = 0; i < e->count; i++) VariantClear(&e->items[i]);
    free(e->items);
    free(e);
}
static HRESULT STDMETHODCALLTYPE mxEnumQI(IEnumVARIANT* This, REFIID riid, void** ppv) {
    if (!ppv) return E_POINTER;
    *ppv = NULL;
    if (IsEqualIID(riid, &IID_IUnknown) || IsEqualIID(riid, &IID_IEnumVARIANT)) {
        *ppv = This;
        This->lpVtbl->AddRef(This);
        return S_OK;
    }
    return E_NOINTERFACE;
}
static ULONG STDMETHODCALLTYPE mxEnumAddRef(IEnumVARIANT* This) {
    MxEnum* e = (MxEnum*)This;
    return (ULONG)InterlockedIncrement(&e->ref);
}
static ULONG STDMETHODCALLTYPE mxEnumRelease(IEnumVARIANT* This) {
    MxEnum* e = (MxEnum*)This;
    LONG r = InterlockedDecrement(&e->ref);
    if (r <= 0) { mxEnumDestroy(e); return 0; }
    return (ULONG)r;
}
static HRESULT STDMETHODCALLTYPE mxEnumNext(IEnumVARIANT* This, ULONG celt, VARIANT* rgVar, ULONG* fetched) {
    MxEnum* e = (MxEnum*)This;
    if (fetched) *fetched = 0;
    if (!rgVar) return E_POINTER;
    ULONG n = 0;
    while (n < celt && e->pos < e->count) {
        VariantInit(&rgVar[n]);
        VariantCopy(&rgVar[n], &e->items[e->pos]);
        e->pos++;
        n++;
    }
    if (fetched) *fetched = n;
    return (n == celt) ? S_OK : S_FALSE;
}
static HRESULT STDMETHODCALLTYPE mxEnumSkip(IEnumVARIANT* This, ULONG celt) {
    MxEnum* e = (MxEnum*)This;
    e->pos += (int)celt;
    if (e->pos > e->count) e->pos = e->count;
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE mxEnumReset(IEnumVARIANT* This) {
    ((MxEnum*)This)->pos = 0;
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE mxEnumClone(IEnumVARIANT* This, IEnumVARIANT** ppEnum) {
    MxEnum* e = (MxEnum*)This;
    if (!ppEnum) return E_POINTER;
    MxEnum* c = (MxEnum*)calloc(1, sizeof(MxEnum));
    if (!c) return E_OUTOFMEMORY;
    c->lpVtbl = e->lpVtbl;
    c->ref = 1;
    c->count = e->count;
    c->pos = e->pos;
    if (e->count > 0) {
        c->items = (VARIANT*)calloc((size_t)e->count, sizeof(VARIANT));
        for (int i = 0; i < e->count; i++) VariantCopy(&c->items[i], &e->items[i]);
    }
    *ppEnum = (IEnumVARIANT*)c;
    return S_OK;
}
static IEnumVARIANTVtbl g_mxEnumVtbl = {
    mxEnumQI, mxEnumAddRef, mxEnumRelease, mxEnumNext, mxEnumSkip, mxEnumReset, mxEnumClone
};
static MxEnum* mxEnumNew(int count) {
    MxEnum* e = (MxEnum*)calloc(1, sizeof(MxEnum));
    if (!e) return NULL;
    e->lpVtbl = &g_mxEnumVtbl;
    e->ref = 1;
    e->count = count;
    if (count > 0) e->items = (VARIANT*)calloc((size_t)count, sizeof(VARIANT));
    return e;
}
static void mxSetEnumResult(VARIANT* r, IEnumVARIANT* en) {
    if (!r) { if (en) en->lpVtbl->Release(en); return; }
    VariantInit(r);
    r->vt = VT_UNKNOWN;
    r->punkVal = (IUnknown*)en;
}
static HRESULT mxEnumFromNodeList(MxNodeList* l, VARIANT* result) {
    MxEnum* e = mxEnumNew(l->count);
    if (!e) return E_OUTOFMEMORY;
    for (int i = 0; i < l->count; i++) {
        e->items[i].vt = VT_DISPATCH;
        e->items[i].pdispVal = (IDispatch*)l->items[i];
        if (l->items[i]) mxAddRef((MxObj*)l->items[i]);
    }
    mxSetEnumResult(result, (IEnumVARIANT*)e);
    return S_OK;
}
static HRESULT mxEnumFromAttrMap(MxAttrMap* m, VARIANT* result) {
    int n = m->elem ? m->elem->nattrs : 0;
    MxEnum* e = mxEnumNew(n);
    if (!e) return E_OUTOFMEMORY;
    for (int i = 0; i < n; i++) {
        e->items[i].vt = VT_DISPATCH;
        e->items[i].pdispVal = (IDispatch*)m->elem->attrs[i];
        if (m->elem->attrs[i]) mxAddRef((MxObj*)m->elem->attrs[i]);
    }
    mxSetEnumResult(result, (IEnumVARIANT*)e);
    return S_OK;
}
static HRESULT mxEnumFromStrings(MxSchema* s, VARIANT* result) {
    MxEnum* e = mxEnumNew(s->count);
    if (!e) return E_OUTOFMEMORY;
    for (int i = 0; i < s->count; i++) {
        e->items[i].vt = VT_BSTR;
        e->items[i].bstrVal = SysAllocString(s->entries[i].ns ? s->entries[i].ns : L"");
    }
    mxSetEnumResult(result, (IEnumVARIANT*)e);
    return S_OK;
}

// --- Writer helpers ---
static MxWriter* mxNewWriter(void) {
    MxWriter* w = (MxWriter*)mxNewObj(MX_K_WRITER, sizeof(MxWriter));
    if (!w) return NULL;
    w->encoding = mxDup(L"UTF-8");
    w->version = mxDup(L"1.0");
    w->omitDecl = 0;
    w->standalone = -1;
    return w;
}
static void mxWriterFlushStartTag(MxWriter* w) {
    if (w->openTag) { mxBufPutC(&w->buf, L'>'); w->openTag = 0; }
}
static void mxWriterStartDoc(MxWriter* w) {
    if (!w->omitDecl) {
        mxBufPut(&w->buf, L"<?xml version=\"");
        mxBufPut(&w->buf, w->version ? w->version : L"1.0");
        mxBufPut(&w->buf, L"\" encoding=\"");
        mxBufPut(&w->buf, w->encoding ? w->encoding : L"UTF-8");
        mxBufPutC(&w->buf, L'"');
        if (w->standalone == 0) mxBufPut(&w->buf, L" standalone=\"no\"");
        else if (w->standalone == 1) mxBufPut(&w->buf, L" standalone=\"yes\"");
        mxBufPut(&w->buf, L"?>\r\n");
    }
}
static void mxWriterStartElem(MxWriter* w, const wchar_t* name) {
    mxWriterFlushStartTag(w);
    mxBufPutC(&w->buf, L'<');
    mxBufPut(&w->buf, name ? name : L"");
    w->openTag = 1;
}
static void mxWriterEndElem(MxWriter* w, const wchar_t* name) {
    if (w->openTag) { mxBufPut(&w->buf, L"/>"); w->openTag = 0; return; }
    mxBufPut(&w->buf, L"</");
    mxBufPut(&w->buf, name ? name : L"");
    mxBufPutC(&w->buf, L'>');
}
static void mxWriterAttr(MxWriter* w, const wchar_t* name, const wchar_t* val) {
    if (!w->openTag) mxWriterFlushStartTag(w);
    mxBufPutC(&w->buf, L' ');
    mxBufPut(&w->buf, name ? name : L"");
    mxBufPut(&w->buf, L"=\"");
    if (w->disableEsc) mxBufPut(&w->buf, val ? val : L"");
    else mxEscapeText(&w->buf, val ? val : L"", 1);
    mxBufPutC(&w->buf, L'"');
}
static void mxWriterChars(MxWriter* w, const wchar_t* s) {
    mxWriterFlushStartTag(w);
    if (w->disableEsc) mxBufPut(&w->buf, s ? s : L"");
    else mxEscapeText(&w->buf, s ? s : L"", 0);
}

// ===========================================================================
// XMLHTTP / ServerXMLHTTP (winhttp.dll dynamic loader)
// ===========================================================================

typedef struct MxXhr {
    MxObj base;
    int isServer;
    wchar_t* method;
    wchar_t* url;
    wchar_t* user;
    wchar_t* pass;
    MxBuf reqHeaders;
    int async;
    int opened;
    int sent;
    volatile LONG aborted;
    int readyState;
    DWORD status;
    wchar_t* statusText;
    unsigned char* body;
    DWORD bodyLen;
    wchar_t* respText;
    wchar_t* respHeaders;
    MxObj* responseXML;      // persistent child
    MxObj* onreadystatechange;
    int timeouts[4];
    int proxySetting;        // -1 unset, 0 preconfig, 1 direct, 2 local proxy, 3 pac
    wchar_t* proxyServer;
    wchar_t* proxyBypass;
    wchar_t* proxyUser;
    wchar_t* proxyPass;
    int options[8];
    int hasOptions;
    void* rsCallback;        // b965: onreadystatechange object (IDispatch*), AddRef'd
    HANDLE doneEvent;        // b965: async completion event
    volatile LONG asyncRunning;
} MxXhr;

typedef struct MxXslTpl {
    MxObj base;
    MxNode* stylesheet;
} MxXslTpl;

typedef struct MxXslProc {
    MxObj base;
    MxNode* input;
    MxNode* stylesheet;
    MxObj* ownerTemplate;
    wchar_t* outText;
    int readyState;
    MxVarCtx vars;
    int startMode;
    wchar_t* startModeStr;
    wchar_t* startModeUri;
} MxXslProc;

static void mxFreeXslObj(MxObj* o) {
    if (!o) return;
    if (o->kind == MX_K_XSLTPL) {
        MxXslTpl* t = (MxXslTpl*)o;
        if (t->stylesheet) mxRelease((MxObj*)t->stylesheet);
        free(t);
    } else if (o->kind == MX_K_XSLPROC) {
        MxXslProc* p = (MxXslProc*)o;
        if (p->input) mxRelease((MxObj*)p->input);
        if (p->stylesheet) mxRelease((MxObj*)p->stylesheet);
        if (p->ownerTemplate) mxRelease(p->ownerTemplate);
        free(p->outText);
        free(p->startModeStr);
        free(p->startModeUri);
        mxVarCtxClear(&p->vars);
        free(p);
    } else {
        free(o);
    }
}

static void mxFreeXhrObj(MxObj* o) {
    MxXhr* x = (MxXhr*)o;
    if (!x) return;
    free(x->method); free(x->url); free(x->user); free(x->pass);
    mxBufFree(&x->reqHeaders);
    free(x->statusText); free(x->body); free(x->respText); free(x->respHeaders);
    free(x->proxyServer); free(x->proxyBypass); free(x->proxyUser); free(x->proxyPass);
    if (x->responseXML) { MxObj* c = x->responseXML; x->responseXML = NULL; c->persistent = 0; c->ref = 0; mxFreeObj(c); }
    if (x->onreadystatechange) { MxObj* c = x->onreadystatechange; x->onreadystatechange = NULL; c->persistent = 0; c->ref = 0; mxFreeObj(c); }
    if (x->rsCallback) { IUnknown* u = (IUnknown*)x->rsCallback; x->rsCallback = NULL; u->lpVtbl->Release(u); }
    if (x->doneEvent) CloseHandle(x->doneEvent);
    free(x);
}

static MxXhr* mxNewXhr(int isServer) {
    MxXhr* x = (MxXhr*)mxNewObj(MX_K_XHR, sizeof(MxXhr));
    if (!x) return NULL;
    x->isServer = isServer;
    x->proxySetting = -1;
    x->timeouts[0] = 30000; x->timeouts[1] = 30000; x->timeouts[2] = 30000; x->timeouts[3] = 30000;
    x->statusText = mxDup(L"");
    x->doneEvent = CreateEventW(NULL, TRUE, TRUE, NULL);
    return x;
}

// --- winhttp.dll dynamic loader ---
typedef HINTERNET (WINAPI *MXWH_OPEN)(LPCWSTR, DWORD, LPCWSTR, LPCWSTR, DWORD);
typedef HINTERNET (WINAPI *MXWH_CONNECT)(HINTERNET, LPCWSTR, INTERNET_PORT, DWORD);
typedef HINTERNET (WINAPI *MXWH_OPENREQ)(HINTERNET, LPCWSTR, LPCWSTR, LPCWSTR, LPCWSTR, LPCWSTR const*, DWORD);
typedef BOOL (WINAPI *MXWH_SENDREQ)(HINTERNET, LPCWSTR, DWORD, LPVOID, DWORD, DWORD, DWORD_PTR);
typedef BOOL (WINAPI *MXWH_RECVRESP)(HINTERNET, LPVOID);
typedef BOOL (WINAPI *MXWH_QUERYHDR)(HINTERNET, DWORD, LPCWSTR, LPVOID, LPDWORD, LPDWORD);
typedef BOOL (WINAPI *MXWH_QUERYAVAIL)(HINTERNET, LPDWORD);
typedef BOOL (WINAPI *MXWH_READDATA)(HINTERNET, LPVOID, DWORD, LPDWORD);
typedef BOOL (WINAPI *MXWH_SETOPT)(HINTERNET, DWORD, LPVOID, DWORD);
typedef BOOL (WINAPI *MXWH_SETTIMEOUTS)(HINTERNET, int, int, int, int);
typedef BOOL (WINAPI *MXWH_CLOSE)(HINTERNET);
typedef BOOL (WINAPI *MXWH_CRACKURL)(LPCWSTR, DWORD, DWORD, LPURL_COMPONENTS);
typedef BOOL (WINAPI *MXWH_ADDREQHDR)(HINTERNET, LPCWSTR, DWORD, DWORD);

typedef struct MxWhApi {
    HMODULE mod;
    MXWH_OPEN Open;
    MXWH_CONNECT Connect;
    MXWH_OPENREQ OpenRequest;
    MXWH_SENDREQ SendRequest;
    MXWH_RECVRESP ReceiveResponse;
    MXWH_QUERYHDR QueryHeaders;
    MXWH_QUERYAVAIL QueryDataAvailable;
    MXWH_READDATA ReadData;
    MXWH_SETOPT SetOption;
    MXWH_SETTIMEOUTS SetTimeouts;
    MXWH_CLOSE CloseHandle;
    MXWH_CRACKURL CrackUrl;
    MXWH_ADDREQHDR AddRequestHeader;
} MxWhApi;
static MxWhApi g_mxWh;
static volatile LONG g_mxWhState = 0;

static int mxWhLoad(void) {
    if (g_mxWhState == 2) return 1;
    LONG prev = InterlockedCompareExchange(&g_mxWhState, 1, 0);
    if (prev != 0) { while (g_mxWhState == 1) Sleep(0); return g_mxWhState == 2; }
    HMODULE m = LoadLibraryW(L"winhttp.dll");
    if (!m) { g_mxWhState = 3; return 0; }
    memset(&g_mxWh, 0, sizeof(g_mxWh));
    g_mxWh.mod = m;
#define MXWH_SYM(f, n) g_mxWh.f = (void*)GetProcAddress(m, n)
    MXWH_SYM(Open, "WinHttpOpen");
    MXWH_SYM(Connect, "WinHttpConnect");
    MXWH_SYM(OpenRequest, "WinHttpOpenRequest");
    MXWH_SYM(SendRequest, "WinHttpSendRequest");
    MXWH_SYM(ReceiveResponse, "WinHttpReceiveResponse");
    MXWH_SYM(QueryHeaders, "WinHttpQueryHeaders");
    MXWH_SYM(QueryDataAvailable, "WinHttpQueryDataAvailable");
    MXWH_SYM(ReadData, "WinHttpReadData");
    MXWH_SYM(SetOption, "WinHttpSetOption");
    MXWH_SYM(SetTimeouts, "WinHttpSetTimeouts");
    MXWH_SYM(CloseHandle, "WinHttpCloseHandle");
    MXWH_SYM(CrackUrl, "WinHttpCrackUrl");
    MXWH_SYM(AddRequestHeader, "WinHttpAddRequestHeaders");
#undef MXWH_SYM
    if (!g_mxWh.Open || !g_mxWh.Connect || !g_mxWh.OpenRequest || !g_mxWh.SendRequest ||
        !g_mxWh.ReceiveResponse || !g_mxWh.QueryHeaders || !g_mxWh.QueryDataAvailable ||
        !g_mxWh.ReadData || !g_mxWh.SetOption || !g_mxWh.CloseHandle || !g_mxWh.CrackUrl) {
        g_mxWhState = 3; return 0;
    }
    g_mxWhState = 2;
    return 1;
}

static wchar_t* mxDecodeHttpBody(const unsigned char* data, DWORD len, const wchar_t* headers) {
    if (!data || len == 0) return mxDup(L"");
    UINT cp = CP_UTF8;
    // charset from headers
    if (headers) {
        const wchar_t* p = headers;
        while (*p) {
            if ((*p == L'c' || *p == L'C') && _wcsnicmp(p, L"charset=", 8) == 0) {
                p += 8;
                wchar_t cs[32]; int k = 0;
                while (*p && *p != L';' && *p != L'\r' && *p != L'\n' && !mxIsWs(*p) && k < 31) cs[k++] = *p++;
                cs[k] = 0;
                if (_wcsicmp(cs, L"utf-8") == 0 || _wcsicmp(cs, L"utf8") == 0) cp = CP_UTF8;
                else if (_wcsicmp(cs, L"gb2312") == 0 || _wcsicmp(cs, L"gbk") == 0 || _wcsicmp(cs, L"gb18030") == 0) cp = 936;
                else if (_wcsicmp(cs, L"iso-8859-1") == 0 || _wcsicmp(cs, L"windows-1252") == 0) cp = 1252;
                break;
            }
            p++;
        }
    }
    DWORD off = 0;
    if (len >= 3 && data[0] == 0xEF && data[1] == 0xBB && data[2] == 0xBF) { off = 3; cp = CP_UTF8; }
    else if (len >= 2 && data[0] == 0xFF && data[1] == 0xFE) {
        DWORD n = (len - 2) / 2;
        wchar_t* out = (wchar_t*)malloc((size_t)(n + 1) * sizeof(wchar_t));
        if (!out) return mxDup(L"");
        memcpy(out, data + 2, (size_t)n * 2);
        out[n] = 0;
        return out;
    }
    int n = MultiByteToWideChar(cp, 0, (const char*)(data + off), (int)(len - off), NULL, 0);
    if (n <= 0 && cp != CP_UTF8) n = MultiByteToWideChar(CP_UTF8, 0, (const char*)(data + off), (int)(len - off), NULL, 0);
    if (n <= 0) return mxDup(L"");
    wchar_t* out = (wchar_t*)malloc((size_t)(n + 1) * sizeof(wchar_t));
    if (!out) return mxDup(L"");
    MultiByteToWideChar(cp, 0, (const char*)(data + off), (int)(len - off), out, n);
    out[n] = 0;
    return out;
}

static void mxXhrSetBody(MxXhr* x, const unsigned char* data, DWORD len) {
    free(x->body);
    x->body = NULL;
    x->bodyLen = 0;
    if (data && len > 0) {
        x->body = (unsigned char*)malloc(len);
        if (x->body) { memcpy(x->body, data, len); x->bodyLen = len; }
    }
    free(x->respText);
    x->respText = mxDecodeHttpBody(x->body, x->bodyLen, x->respHeaders);
}

// Simple synchronous HTTP fetch; returns 1 on HTTP exchange completed.
// b965: XMLHTTP readyState 变化 -> 若 onreadystatechange 属性设了对象，调它的默认成员 (DISPID_VALUE)
static void mxXhrFireReadyState(MxXhr* x) {
    if (!x || !x->rsCallback) return;
    IDispatch* cb = (IDispatch*)x->rsCallback;
    DISPPARAMS dp;
    memset(&dp, 0, sizeof(dp));
    VARIANT res;
    VariantInit(&res);
    cb->lpVtbl->Invoke(cb, DISPID_VALUE, &IID_NULL, LOCALE_USER_DEFAULT,
                       DISPATCH_METHOD | DISPATCH_PROPERTYGET, &dp, &res, NULL, NULL);
    VariantClear(&res);
}
static void mxXhrSetReady(MxXhr* x, int rs) {
    if (!x) return;
    int changed = (x->readyState != rs);
    x->readyState = rs;
    if (changed) mxXhrFireReadyState(x);
}

// b967: process-wide cookie jar (XMLHTTP / ServerXMLHTTP)
#define MX_COOKIE_MAX 64
typedef struct MxCookie {
    wchar_t host[128];
    wchar_t name[64];
    wchar_t value[256];
    wchar_t path[128];
} MxCookie;
static MxCookie g_mxCookies[MX_COOKIE_MAX];
static int g_mxCookieCount = 0;
static CRITICAL_SECTION* g_mxCookieCs = NULL;

static void mxCookieLock(void) {
    if (!g_mxCookieCs) {
        CRITICAL_SECTION* cs = (CRITICAL_SECTION*)malloc(sizeof(CRITICAL_SECTION));
        if (cs) { InitializeCriticalSection(cs); g_mxCookieCs = cs; }
    }
    if (g_mxCookieCs) EnterCriticalSection(g_mxCookieCs);
}
static void mxCookieUnlock(void) { if (g_mxCookieCs) LeaveCriticalSection(g_mxCookieCs); }

static void mxCookieStoreSet(const wchar_t* host, const wchar_t* rawHeaders) {
    if (!host || !host[0] || !rawHeaders) return;
    const wchar_t* p = rawHeaders;
    while (*p) {
        const wchar_t* nl = wcschr(p, L'\n');
        int len = nl ? (int)(nl - p) : (int)wcslen(p);
        if (len > 11 && _wcsnicmp(p, L"Set-Cookie:", 11) == 0) {
            const wchar_t* v = p + 11;
            const wchar_t* e = p + len;
            while (v < e && (*v == L' ' || *v == L'\t')) v++;
            const wchar_t* semi = v;
            while (semi < e && *semi != L';' && *semi != L'\r') semi++;
            const wchar_t* eq = v;
            while (eq < semi && *eq != L'=') eq++;
            if (eq < semi) {
                wchar_t name[64]; wchar_t val[256]; wchar_t path[128];
                int nlen = (int)(eq - v); if (nlen > 63) nlen = 63;
                wmemcpy(name, v, (size_t)nlen); name[nlen] = 0;
                int vlen = (int)(semi - eq - 1);
                if (vlen < 0) vlen = 0;
                if (vlen > 255) vlen = 255;
                wmemcpy(val, eq + 1, (size_t)vlen); val[vlen] = 0;
                while (vlen > 0 && (val[vlen - 1] == L' ' || val[vlen - 1] == L'\r')) val[--vlen] = 0;
                path[0] = 0;
                const wchar_t* a = semi;
                while (a < e) {
                    while (a < e && (*a == L';' || *a == L' ' || *a == L'\r' || *a == L'\t')) a++;
                    if (a >= e) break;
                    const wchar_t* as = a;
                    while (a < e && *a != L';' && *a != L'\r') a++;
                    if ((a - as) > 5 && _wcsnicmp(as, L"Path=", 5) == 0) {
                        int pl = (int)(a - as - 5);
                        if (pl > 127) pl = 127;
                        wmemcpy(path, as + 5, (size_t)pl); path[pl] = 0;
                    }
                }
                if (!path[0]) wcscpy(path, L"/");
                // trim trailing spaces on name
                while (nlen > 0 && name[nlen - 1] == L' ') name[--nlen] = 0;
                mxCookieLock();
                int slot = -1;
                for (int i = 0; i < g_mxCookieCount && i < MX_COOKIE_MAX; i++) {
                    if (_wcsicmp(g_mxCookies[i].host, host) == 0 &&
                        wcscmp(g_mxCookies[i].name, name) == 0 &&
                        wcscmp(g_mxCookies[i].path, path) == 0) { slot = i; break; }
                }
                if (slot < 0) {
                    if (g_mxCookieCount < MX_COOKIE_MAX) slot = g_mxCookieCount++;
                    else slot = 0; /* full: overwrite slot 0 */
                }
                wcsncpy(g_mxCookies[slot].host, host, 127); g_mxCookies[slot].host[127] = 0;
                wcsncpy(g_mxCookies[slot].name, name, 63); g_mxCookies[slot].name[63] = 0;
                wcsncpy(g_mxCookies[slot].value, val, 255); g_mxCookies[slot].value[255] = 0;
                wcsncpy(g_mxCookies[slot].path, path, 127); g_mxCookies[slot].path[127] = 0;
                mxCookieUnlock();
            }
        }
        if (!nl) break;
        p = nl + 1;
    }
}

static void mxCookieAppendHeader(const wchar_t* host, const wchar_t* path, MxBuf* hdr) {
    if (!host || !path || !hdr) return;
    wchar_t line[1024]; line[0] = 0;
    mxCookieLock();
    for (int i = 0; i < g_mxCookieCount && i < MX_COOKIE_MAX; i++) {
        MxCookie* c = &g_mxCookies[i];
        if (_wcsicmp(c->host, host) != 0) continue;
        size_t pl = wcslen(c->path);
        if (pl > 0 && wcsncmp(path, c->path, pl) != 0) continue;
        size_t need = wcslen(c->name) + wcslen(c->value) + 4;
        if (wcslen(line) + need >= 1020) break;
        if (line[0]) wcscat(line, L"; ");
        wcscat(line, c->name);
        wcscat(line, L"=");
        wcscat(line, c->value);
    }
    mxCookieUnlock();
    if (line[0]) {
        mxBufPut(hdr, L"Cookie: ");
        mxBufPut(hdr, line);
        mxBufPut(hdr, L"\r\n");
    }
}

static int mxXhrDoSend(MxXhr* x, const void* body, DWORD bodyLen, const wchar_t* contentType) {
    if (!x->url || !x->url[0]) return 0;
    // b969: res:// -- local resource via file read (no WinHTTP involved)
    if (_wcsnicmp(x->url, L"res://", 6) == 0) {
        wchar_t rpath[4096];
        if (!mxResToPath(x->url, rpath, 4096)) return 0;
        DWORD len = 0;
        unsigned char* data = mxReadFileBytesAlloc(rpath, &len);
        if (!data) return 0;
        x->status = 200;
        mxSetStr(&x->statusText, L"OK");
        mxSetStr(&x->respHeaders, L"Content-Type: text/xml\r\n");
        mxXhrSetBody(x, data, len);
        free(data);
        mxXhrSetReady(x, 4);
        return 1;
    }
    if (!mxWhLoad()) return 0;
    URL_COMPONENTS uc;
    memset(&uc, 0, sizeof(uc));
    uc.dwStructSize = sizeof(uc);
    wchar_t host[256] = L"", path[2048] = L"", extra[2048] = L"", user[128] = L"", pass[128] = L"";
    uc.lpszHostName = host; uc.dwHostNameLength = 255;
    uc.lpszUrlPath = path; uc.dwUrlPathLength = 2047;
    uc.lpszExtraInfo = extra; uc.dwExtraInfoLength = 2047;
    uc.lpszUserName = user; uc.dwUserNameLength = 127;
    uc.lpszPassword = pass; uc.dwPasswordLength = 127;
    if (!g_mxWh.CrackUrl(x->url, (DWORD)wcslen(x->url), 0, &uc)) {
        // maybe bare host/path — reject
        return 0;
    }
    int https = (uc.nScheme == INTERNET_SCHEME_HTTPS);
    wchar_t fullPath[4096];
    _snwprintf(fullPath, 4095, L"%ls%ls", path, extra);
    fullPath[4095] = 0;
    if (!fullPath[0]) wcscpy(fullPath, L"/");

    DWORD access = WINHTTP_ACCESS_TYPE_DEFAULT_PROXY;
    if (x->proxySetting == 1) access = WINHTTP_ACCESS_TYPE_NO_PROXY;
    else if (x->proxySetting == 3) access = 3; // WINHTTP_ACCESS_TYPE_AUTOMATIC_PROXY
#ifndef WINHTTP_ACCESS_TYPE_AUTOMATIC_PROXY
#define WINHTTP_ACCESS_TYPE_AUTOMATIC_PROXY 4
#endif
    const wchar_t* proxy = NULL;
    if (x->proxySetting == 2 && x->proxyServer && x->proxyServer[0]) proxy = x->proxyServer;
    HINTERNET hSession = g_mxWh.Open(L"Microsoft XML", access, proxy, NULL, 0);
    if (!hSession) {
        hSession = g_mxWh.Open(L"Microsoft XML", WINHTTP_ACCESS_TYPE_DEFAULT_PROXY, NULL, NULL, 0);
    }
    if (!hSession) return 0;
    if (g_mxWh.SetTimeouts)
        g_mxWh.SetTimeouts(hSession, x->timeouts[0], x->timeouts[1], x->timeouts[2], x->timeouts[3]);
    // modern TLS default with fallback
    {
        DWORD prot = WINHTTP_FLAG_SECURE_PROTOCOL_TLS1_2 | WINHTTP_FLAG_SECURE_PROTOCOL_TLS1_3;
        if (!g_mxWh.SetOption(hSession, WINHTTP_OPTION_SECURE_PROTOCOLS, &prot, sizeof(prot))) {
            prot = WINHTTP_FLAG_SECURE_PROTOCOL_TLS1_2;
            g_mxWh.SetOption(hSession, WINHTTP_OPTION_SECURE_PROTOCOLS, &prot, sizeof(prot));
        }
    }
    HINTERNET hConnect = g_mxWh.Connect(hSession, host, uc.nPort, 0);
    if (!hConnect) { g_mxWh.CloseHandle(hSession); return 0; }
    HINTERNET hReq = g_mxWh.OpenRequest(hConnect, (x->method && x->method[0]) ? x->method : L"GET",
                                        fullPath, NULL, WINHTTP_NO_REFERER, WINHTTP_DEFAULT_ACCEPT_TYPES,
                                        https ? WINHTTP_FLAG_SECURE : 0);
    if (!hReq) {
        g_mxWh.CloseHandle(hConnect); g_mxWh.CloseHandle(hSession); return 0;
    }
    // b967: gzip / deflate 自动解压（WinHTTP 8.1+；未认此选项时失败无害）
    {
        DWORD dec = WINHTTP_DECOMPRESSION_FLAG_ALL;
        g_mxWh.SetOption(hReq, WINHTTP_OPTION_DECOMPRESSION, &dec, sizeof(dec));
    }
    // headers
    MxBuf hdr; mxBufInit(&hdr);
    if (x->reqHeaders.p && x->reqHeaders.len > 0) mxBufPut(&hdr, x->reqHeaders.p);
    if (contentType && contentType[0]) {
        if (!(x->reqHeaders.p && wcsstr(x->reqHeaders.p, L"Content-Type"))) {
            mxBufPut(&hdr, L"Content-Type: ");
            mxBufPut(&hdr, contentType);
            mxBufPut(&hdr, L"\r\n");
        }
    }
    // b967: gzip/deflate（没自己设 Accept-Encoding 时自动加）+ cookie jar
    if (!(x->reqHeaders.p && wcsstr(x->reqHeaders.p, L"Accept-Encoding"))) {
        mxBufPut(&hdr, L"Accept-Encoding: gzip, deflate\r\n");
    }
    mxCookieAppendHeader(host, fullPath, &hdr);
    BOOL ok = g_mxWh.SendRequest(hReq, hdr.p ? hdr.p : WINHTTP_NO_ADDITIONAL_HEADERS,
                                 hdr.p ? (DWORD)-1L : 0, (LPVOID)body, bodyLen, bodyLen, 0);
    mxBufFree(&hdr);
    if (ok) ok = g_mxWh.ReceiveResponse(hReq, NULL);
    if (!ok) {
        g_mxWh.CloseHandle(hReq); g_mxWh.CloseHandle(hConnect); g_mxWh.CloseHandle(hSession);
        return 0;
    }
    mxXhrSetReady(x, 3);
    // status
    DWORD status = 0, sz = sizeof(status);
    g_mxWh.QueryHeaders(hReq, WINHTTP_QUERY_STATUS_CODE | WINHTTP_QUERY_FLAG_NUMBER,
                        WINHTTP_HEADER_NAME_BY_INDEX, &status, &sz, WINHTTP_NO_HEADER_INDEX);
    x->status = status;
    wchar_t stext[256] = L""; sz = sizeof(stext);
    if (g_mxWh.QueryHeaders(hReq, WINHTTP_QUERY_STATUS_TEXT, WINHTTP_HEADER_NAME_BY_INDEX,
                            stext, &sz, WINHTTP_NO_HEADER_INDEX)) {
        stext[255] = 0;
        mxSetStr(&x->statusText, stext);
    }
    // raw headers
    wchar_t raw[8192]; sz = sizeof(raw);
    if (g_mxWh.QueryHeaders(hReq, WINHTTP_QUERY_RAW_HEADERS_CRLF, WINHTTP_HEADER_NAME_BY_INDEX,
                            raw, &sz, WINHTTP_NO_HEADER_INDEX)) {
        raw[8191] = 0;
        mxSetStr(&x->respHeaders, raw);
        mxCookieStoreSet(host, raw);
    }
    // body
    unsigned char* bodyData = NULL;
    DWORD bodyCap = 0, respLen = 0;
    for (;;) {
        DWORD avail = 0;
        if (!g_mxWh.QueryDataAvailable(hReq, &avail) || avail == 0) break;
        if (respLen + avail + 1 > bodyCap) {
            DWORD nc = bodyCap ? bodyCap * 2 : 4096;
            while (nc < respLen + avail + 1) nc *= 2;
            unsigned char* nb = (unsigned char*)realloc(bodyData, nc);
            if (!nb) break;
            bodyData = nb; bodyCap = nc;
        }
        DWORD got = 0;
        if (!g_mxWh.ReadData(hReq, bodyData + respLen, avail, &got) || got == 0) break;
        respLen += got;
    }
    mxXhrSetBody(x, bodyData, respLen);
    free(bodyData);
    g_mxWh.CloseHandle(hReq);
    g_mxWh.CloseHandle(hConnect);
    g_mxWh.CloseHandle(hSession);
    mxXhrSetReady(x, 4);
    return 1;
}

// b965: send 工作体（同步直接调；async 由线程调）
static void mxXhrSendWorker(MxXhr* x, unsigned char* body, DWORD bodyLen, const wchar_t* contentType) {
    int ok = mxXhrDoSend(x, body, bodyLen, contentType);
    if (!ok) {
        x->status = 0;
        mxSetStr(&x->statusText, L"");
        free(x->respText); x->respText = mxDup(L"");
        mxXhrSetReady(x, 4);
    }
}

typedef struct MxXhrAsyncArg {
    MxXhr* x;
    unsigned char* body;
    DWORD bodyLen;
    const wchar_t* contentType;
} MxXhrAsyncArg;

static DWORD WINAPI mxXhrAsyncProc(LPVOID p) {
    MxXhrAsyncArg* a = (MxXhrAsyncArg*)p;
    if (a && a->x) {
        mxXhrSendWorker(a->x, a->body, a->bodyLen, a->contentType);
        InterlockedExchange(&a->x->asyncRunning, 0);
        if (a->x->doneEvent) SetEvent(a->x->doneEvent);
        mxRelease((MxObj*)a->x);
    }
    if (a) { free(a->body); free(a); }
    return 0;
}

// ===========================================================================
// Dispatch: name tables and GetIDsOfNames
// ===========================================================================

typedef struct MxNameDid { const wchar_t* name; int did; } MxNameDid;
#define MX_DID_NONE (-2147483647)

static int mxLookupTable(const MxNameDid* t, int n, const wchar_t* name) {
    if (!name) return MX_DID_NONE;
    for (int i = 0; i < n; i++) {
        if (_wcsicmp(t[i].name, name) == 0) return t[i].did;
    }
    return MX_DID_NONE;
}
#define MX_ARRAY_COUNT(a) ((int)(sizeof(a) / sizeof((a)[0])))

static const MxNameDid kMxNodeNames[] = {
    { L"nodeName", 2 }, { L"nodeValue", 3 }, { L"nodeType", 4 },
    { L"parentNode", 6 }, { L"childNodes", 7 }, { L"firstChild", 8 }, { L"lastChild", 9 },
    { L"previousSibling", 10 }, { L"nextSibling", 11 }, { L"attributes", 12 },
    { L"insertBefore", 13 }, { L"replaceChild", 14 }, { L"removeChild", 15 },
    { L"appendChild", 16 }, { L"hasChildNodes", 17 }, { L"ownerDocument", 18 },
    { L"cloneNode", 19 }, { L"nodeTypeString", 21 }, { L"specified", 22 },
    { L"definition", 23 }, { L"text", 24 }, { L"nodeTypedValue", 25 },
    { L"dataType", 26 }, { L"xml", 27 }, { L"transformNode", 28 },
    { L"selectNodes", 29 }, { L"selectSingleNode", 30 }, { L"parsed", 31 },
    { L"namespaceURI", 32 }, { L"prefix", 33 }, { L"baseName", 34 },
    { L"transformNodeToObject", 35 },
    { L"tagName", 97 }, { L"getAttribute", 99 }, { L"setAttribute", 100 },
    { L"removeAttribute", 101 }, { L"getAttributeNode", 102 },
    { L"setAttributeNode", 103 }, { L"removeAttributeNode", 104 },
    { L"getElementsByTagName", 105 }, { L"normalize", 106 },
    { L"data", 109 }, { L"length", 110 }, { L"substringData", 111 },
    { L"appendData", 112 }, { L"insertData", 113 }, { L"deleteData", 114 },
    { L"replaceData", 115 }, { L"splitText", 123 },
    { L"name", 131 }, { L"value", 120 }, { L"target", 127 },
    { L"entities", 132 }, { L"notations", 133 },
    { L"publicId", 140 }, { L"systemId", 141 }, { L"notationName", 142 },
    // b972: IXTLRuntime methods (node-level XSLT runtime helpers; real DIDs 187..195)
    { L"uniqueID", 187 }, { L"depth", 188 }, { L"childNumber", 189 },
    { L"ancestorChildNumber", 190 }, { L"absoluteChildNumber", 191 },
    { L"formatIndex", 192 }, { L"formatNumber", 193 },
    { L"formatDate", 194 }, { L"formatTime", 195 },
};

static const MxNameDid kMxDocNames[] = {
    { L"doctype", 38 }, { L"implementation", 39 }, { L"documentElement", 40 },
    { L"createElement", 41 }, { L"createDocumentFragment", 42 },
    { L"createTextNode", 43 }, { L"createComment", 44 },
    { L"createCDATASection", 45 }, { L"createProcessingInstruction", 46 },
    { L"createAttribute", 47 }, { L"createEntityReference", 49 },
    { L"getElementsByTagName", 50 }, { L"createNode", 54 }, { L"nodeFromID", 56 },
    { L"load", 58 }, { L"parseError", 59 }, { L"url", 60 }, { L"async", 61 },
    { L"abort", 62 }, { L"loadXML", 63 }, { L"save", 64 },
    { L"validateOnParse", 65 }, { L"resolveExternals", 66 },
    { L"preserveWhiteSpace", 67 }, { L"onreadystatechange", 68 },
    { L"ondataavailable", 69 }, { L"ontransformnode", 70 },
    { L"namespaces", 201 }, { L"schemas", 202 }, { L"validate", 203 },
    { L"setProperty", 204 }, { L"getProperty", 205 }, { L"validateNode", 208 },
    { L"importNode", 209 }, { L"readyState", -525 },
    { L"createElementNS", 41 }, { L"getElementsByTagNameNS", 50 },
};

static const MxNameDid kMxListNames[] = {
    { L"item", 0 }, { L"length", 74 }, { L"nextNode", 76 }, { L"reset", 77 },
    { L"expr", 81 }, { L"context", 82 }, { L"peekNode", 83 }, { L"matches", 84 },
    { L"removeNext", 85 }, { L"removeAll", 86 }, { L"clone", 87 },
    { L"getProperty", 88 }, { L"setProperty", 89 }, { L"GetEnumerator", -4 },
};

static const MxNameDid kMxAttrMapNames[] = {
    { L"item", 0 }, { L"length", 74 }, { L"getNamedItem", 83 },
    { L"setNamedItem", 84 }, { L"removeNamedItem", 85 },
    { L"getQualifiedItem", 87 }, { L"removeQualifiedItem", 88 },
    { L"nextNode", 89 }, { L"reset", 90 }, { L"GetEnumerator", -4 },
};

static const MxNameDid kMxParseErrNames[] = {
    { L"errorCode", 0 }, { L"url", 179 }, { L"reason", 180 }, { L"srcText", 181 },
    { L"line", 182 }, { L"linepos", 183 }, { L"filepos", 184 },
    { L"allErrors", 187 }, { L"errorParameters", 188 },
    { L"errorParametersCount", 189 }, { L"errorXPath", 190 },
};

static const MxNameDid kMxErrColNames[] = {
    { L"item", 0 }, { L"length", 193 }, { L"next", 194 }, { L"reset", 195 },
    { L"GetEnumerator", -4 },
};

static const MxNameDid kMxSchemaNames[] = {
    { L"namespaceURI", 0 }, { L"add", 3 }, { L"get", 4 }, { L"remove", 5 },
    { L"length", 6 }, { L"addCollection", 8 }, { L"validate", 1419 },
    { L"validateOnLoad", 1420 }, { L"getSchema", 1421 },
    { L"getDeclaration", 1422 }, { L"GetEnumerator", -4 },
    { L"schemaDeclHandler", 1490 },
};
// b971: ISchema* object model (ISchemaItem + all derived) / ISchemaItemCollection / ISchemaStringCollection
static const MxNameDid kMxSchemaObjNames[] = {
    { L"name", 1457 }, { L"namespaceURI", 1459 }, { L"schema", 1467 }, { L"id", 1440 },
    { L"itemType", 1446 }, { L"unhandledAttributes", 1478 },
    { L"targetNamespace", 1474 }, { L"version", 1481 }, { L"types", 1477 },
    { L"elements", 1434 }, { L"attributes", 1427 }, { L"attributeGroups", 1426 },
    { L"modelGroups", 1456 }, { L"notations", 1460 }, { L"schemaLocations", 1468 },
    { L"minOccurs", 1455 }, { L"maxOccurs", 1451 }, { L"type", 1476 }, { L"scope", 1469 },
    { L"defaultValue", 1431 }, { L"fixedValue", 1438 }, { L"isNillable", 1443 },
    { L"identityConstraints", 1441 }, { L"substitutionGroup", 1471 },
    { L"substitutionGroupExclusions", 1472 }, { L"disallowedSubstitutions", 1433 },
    { L"isReference", 1444 }, { L"use", 1479 },
    { L"baseTypes", 1428 }, { L"final", 1437 }, { L"variety", 1480 }, { L"derivedBy", 1432 },
    { L"minExclusive", 1452 }, { L"minInclusive", 1453 }, { L"maxExclusive", 1448 }, { L"maxInclusive", 1449 },
    { L"totalDigits", 1475 }, { L"fractionDigits", 1439 }, { L"length", 1447 }, { L"minLength", 1454 },
    { L"maxLength", 1450 }, { L"enumeration", 1435 }, { L"whitespace", 1482 }, { L"patterns", 1462 },
    { L"isAbstract", 1442 }, { L"anyAttribute", 1425 }, { L"contentType", 1430 }, { L"contentModel", 1429 },
    { L"prohibitedSubstitutions", 1464 }, { L"isValid", 1445 },
    { L"namespaces", 1458 }, { L"processContents", 1463 }, { L"particles", 1461 },
    { L"selector", 1470 }, { L"fields", 1436 }, { L"referencedKey", 1466 },
    { L"systemIdentifier", 1473 }, { L"publicIdentifier", 1465 },
    { L"writeAnnotation", 1483 },
};
static const MxNameDid kMxSchemaICollNames[] = {
    { L"item", 0 }, { L"length", 1447 }, { L"itemByName", 1423 }, { L"itemByQName", 1424 },
    { L"GetEnumerator", -4 },
};
static const MxNameDid kMxSchemaStrCollNames[] = {
    { L"item", 0 }, { L"length", 1447 }, { L"GetEnumerator", -4 },
};

static const MxNameDid kMxImplNames[] = {
    { L"hasFeature", 145 },
};

static const MxNameDid kMxXhrNames[] = {
    { L"open", 1 }, { L"setRequestHeader", 2 }, { L"getResponseHeader", 3 },
    { L"getAllResponseHeaders", 4 }, { L"send", 5 }, { L"abort", 6 },
    { L"status", 7 }, { L"statusText", 8 }, { L"responseXML", 9 },
    { L"responseText", 10 }, { L"responseBody", 11 }, { L"responseStream", 12 },
    { L"readyState", 13 }, { L"onreadystatechange", 14 },
    { L"setTimeouts", 15 }, { L"waitForResponse", 16 }, { L"getOption", 17 },
    { L"setOption", 18 }, { L"setProxy", 19 }, { L"setProxyCredentials", 20 },
};

static const MxNameDid kMxXslTplNames[] = {
    { L"stylesheet", 2 }, { L"createProcessor", 3 },
};

static const MxNameDid kMxXslProcNames[] = {
    { L"input", 2 }, { L"ownerTemplate", 3 }, { L"setStartMode", 4 },
    { L"startMode", 5 }, { L"startModeURI", 6 }, { L"output", 7 },
    { L"transform", 8 }, { L"reset", 9 }, { L"readyState", 10 },
    { L"addParameter", 11 }, { L"addObject", 12 }, { L"stylesheet", 13 },
    { L"setParameter", 21 }, { L"setProperty", 22 },
};

static const MxNameDid kMxWriterNames[] = {
    { L"output", 1385 }, { L"encoding", 1387 }, { L"byteOrderMark", 1388 },
    { L"indent", 1389 }, { L"standalone", 1390 }, { L"omitXMLDeclaration", 1391 },
    { L"version", 1392 }, { L"disableOutputEscaping", 1393 }, { L"flush", 1394 },
    { L"startDocument", 1323 }, { L"endDocument", 1324 },
    { L"startPrefixMapping", 1325 }, { L"endPrefixMapping", 1326 },
    { L"startElement", 1327 }, { L"endElement", 1328 },
    { L"characters", 1329 }, { L"ignorableWhitespace", 1330 },
    { L"processingInstruction", 1331 }, { L"skippedEntity", 1332 },
    { L"documentLocator", 1322 },
};

// b968: legacy MSXML 1.0 SOM (Msxml.XMLDocument / IXMLDocument(2) / IXMLElement(2) /
// IXMLElementCollection / IXMLAttribute).  Real DIDs from msxml3 typelib; the
// load/loadXML/xml entries are C3 extensions (the real XMLDocumentClass has no
// load path at all -- measured: GetIDsOfNames("load") returns DISP_E_UNKNOWNNAME).
static const MxNameDid kMxLegDocNames[] = {
    { L"root", 65637 }, { L"fileSize", 65638 }, { L"fileModifiedDate", 65639 },
    { L"fileUpdatedDate", 65640 }, { L"url", 65641 }, { L"mimeType", 65642 },
    { L"readyState", 65643 }, { L"createElement", 65644 }, { L"charset", 65645 },
    { L"version", 65646 }, { L"doctype", 65647 }, { L"dtdURL", 65648 },
    { L"async", 65649 },
    { L"load", 65650 }, { L"loadXML", 65651 }, { L"xml", 65652 },
    { L"GetErrorInfo", 65653 },
};
static const MxNameDid kMxLegElemNames[] = {
    { L"tagName", 65737 }, { L"parent", 65738 }, { L"setAttribute", 65739 },
    { L"getAttribute", 65740 }, { L"removeAttribute", 65741 },
    { L"children", 65742 }, { L"type", 65743 }, { L"text", 65744 },
    { L"addChild", 65745 }, { L"removeChild", 65746 }, { L"attributes", 65747 },
};
static const MxNameDid kMxLegCollNames[] = {
    { L"length", 65537 }, { L"item", 65539 }, { L"GetEnumerator", -4 },
};
static const MxNameDid kMxLegAttrNames[] = {
    { L"name", 65937 }, { L"value", 65938 },
};
// b968: MXNamespaceManager (IVBMXNamespaceManager + IMXNamespaceManager raw members)
static const MxNameDid kMxNsMgrNames[] = {
    { L"allowOverride", 1406 }, { L"reset", 1407 }, { L"pushContext", 1408 },
    { L"pushNodeContext", 1409 }, { L"popContext", 1410 }, { L"declarePrefix", 1411 },
    { L"getDeclaredPrefixes", 1412 }, { L"getPrefixes", 1413 }, { L"getURI", 1414 },
    { L"getURIFromNode", 1415 },
    { L"putAllowOverride", -1001 }, { L"getAllowOverride", -1002 },
    { L"getDeclaredPrefix", -1003 }, { L"getPrefix", -1004 },
};
static const MxNameDid kMxNsPrefixNames[] = {
    { L"item", 0 }, { L"length", 1416 }, { L"GetEnumerator", -4 },
};
// b968: XMLParser (C3 IDispatch surface; the real Msxml2.XMLParser object only
// implements IUnknown -- QI(IDispatch) returns E_NOINTERFACE, measured).
static const MxNameDid kMxXmlParserNames[] = {
    { L"version", 1 }, { L"parse", 2 }, { L"load", 3 }, { L"loadXML", 4 },
    { L"xml", 5 }, { L"documentElement", 6 }, { L"parseError", 7 },
    { L"readyState", 8 }, { L"async", 9 }, { L"validateOnParse", 10 },
    { L"resolveExternals", 11 }, { L"preserveWhiteSpace", 12 },
    { L"charset", 13 }, { L"url", 14 }, { L"line", 15 }, { L"linepos", 16 },
    { L"filepos", 17 }, { L"errorCode", 18 }, { L"reason", 19 },
};
// b969: DSOControl (IDSOControl)
static const MxNameDid kMxDsoNames[] = {
    { L"XMLDocument", 65537 }, { L"JavaDSOCompatible", 65538 }, { L"readyState", -525 },
};
// b970: SAX (IVBSAXXMLReader + IMXReaderControl / IVBSAXAttributes + IMXAttributes / IVBSAXLocator)
static const MxNameDid kMxSaxReaderNames[] = {
    { L"getFeature", 1282 }, { L"putFeature", 1283 }, { L"getProperty", 1284 },
    { L"putProperty", 1285 }, { L"entityResolver", 1286 }, { L"contentHandler", 1287 },
    { L"dtdHandler", 1288 }, { L"errorHandler", 1289 }, { L"baseURL", 1290 },
    { L"secureBaseURL", 1291 }, { L"parse", 1292 }, { L"parseURL", 1293 },
    { L"abort", 1398 }, { L"resume", 1399 }, { L"suspend", 1400 },
    // b972: vtable-style ISAXXMLReader / ISAXXMLFilter accessors + lexical/decl handler properties
    { L"getEntityResolver", 1501 }, { L"putEntityResolver", 1502 },
    { L"getContentHandler", 1503 }, { L"putContentHandler", 1504 },
    { L"getDTDHandler", 1505 }, { L"putDTDHandler", 1506 },
    { L"getErrorHandler", 1507 }, { L"putErrorHandler", 1508 },
    { L"getBaseURL", 1509 }, { L"putBaseURL", 1510 },
    { L"getSecureBaseURL", 1511 }, { L"putSecureBaseURL", 1512 },
    { L"getParent", 1513 }, { L"putParent", 1514 },
    { L"lexicalHandler", 1515 }, { L"declHandler", 1516 },
};
static const MxNameDid kMxSaxAttrsNames[] = {
    { L"length", 1344 }, { L"getURI", 1345 }, { L"getLocalName", 1346 },
    { L"getQName", 1347 }, { L"getIndexFromName", 1348 }, { L"getIndexFromQName", 1349 },
    { L"getType", 1350 }, { L"getTypeFromName", 1351 }, { L"getTypeFromQName", 1352 },
    { L"getValue", 1353 }, { L"getValueFromName", 1354 }, { L"getValueFromQName", 1355 },
    { L"addAttribute", 1373 }, { L"addAttributeFromIndex", 1383 }, { L"clear", 1374 },
    { L"removeAttribute", 1375 }, { L"setAttribute", 1376 }, { L"setAttributes", 1377 },
    { L"setLocalName", 1378 }, { L"setQName", 1379 }, { L"setType", 1380 },
    { L"setURI", 1381 }, { L"setValue", 1382 },
    { L"getLength", 1344 }, { L"getName", 1356 },
};
static const MxNameDid kMxSaxLocNames[] = {
    { L"columnNumber", 1313 }, { L"lineNumber", 1314 }, { L"publicId", 1315 }, { L"systemId", 1316 },
    { L"getColumnNumber", 1313 }, { L"getLineNumber", 1314 },
    { L"getPublicId", 1315 }, { L"getSystemId", 1316 },
};

static int mxLookupName(int kind, const wchar_t* name) {
    if (!name) return MX_DID_NONE;
    if (_wcsicmp(name, L"_NewEnum") == 0) return -4;
    switch (kind) {
    case MX_K_DOC:
        { int d = mxLookupTable(kMxDocNames, MX_ARRAY_COUNT(kMxDocNames), name); if (d != MX_DID_NONE) return d; }
        return mxLookupTable(kMxNodeNames, MX_ARRAY_COUNT(kMxNodeNames), name);
    case MX_K_NODE:
        return mxLookupTable(kMxNodeNames, MX_ARRAY_COUNT(kMxNodeNames), name);
    case MX_K_NODELIST:
    case MX_K_SELECTION:
        return mxLookupTable(kMxListNames, MX_ARRAY_COUNT(kMxListNames), name);
    case MX_K_ATTRMAP:
        return mxLookupTable(kMxAttrMapNames, MX_ARRAY_COUNT(kMxAttrMapNames), name);
    case MX_K_PARSEERR:
        return mxLookupTable(kMxParseErrNames, MX_ARRAY_COUNT(kMxParseErrNames), name);
    case MX_K_ERRCOL:
        return mxLookupTable(kMxErrColNames, MX_ARRAY_COUNT(kMxErrColNames), name);
    case MX_K_SCHEMA:
        return mxLookupTable(kMxSchemaNames, MX_ARRAY_COUNT(kMxSchemaNames), name);
    case MX_K_SCHEMAOBJ:
        return mxLookupTable(kMxSchemaObjNames, MX_ARRAY_COUNT(kMxSchemaObjNames), name);
    case MX_K_SCHEMAICOLL:
        return mxLookupTable(kMxSchemaICollNames, MX_ARRAY_COUNT(kMxSchemaICollNames), name);
    case MX_K_SCHEMASTRCOLL:
        return mxLookupTable(kMxSchemaStrCollNames, MX_ARRAY_COUNT(kMxSchemaStrCollNames), name);
    case MX_K_IMPL:
        return mxLookupTable(kMxImplNames, MX_ARRAY_COUNT(kMxImplNames), name);
    case MX_K_XHR:
        return mxLookupTable(kMxXhrNames, MX_ARRAY_COUNT(kMxXhrNames), name);
    case MX_K_XSLTPL:
        return mxLookupTable(kMxXslTplNames, MX_ARRAY_COUNT(kMxXslTplNames), name);
    case MX_K_XSLPROC:
        return mxLookupTable(kMxXslProcNames, MX_ARRAY_COUNT(kMxXslProcNames), name);
    case MX_K_WRITER:
        return mxLookupTable(kMxWriterNames, MX_ARRAY_COUNT(kMxWriterNames), name);
    case MX_K_LEGDOC:
        return mxLookupTable(kMxLegDocNames, MX_ARRAY_COUNT(kMxLegDocNames), name);
    case MX_K_LEGELEM:
        return mxLookupTable(kMxLegElemNames, MX_ARRAY_COUNT(kMxLegElemNames), name);
    case MX_K_LEGCOLL:
        return mxLookupTable(kMxLegCollNames, MX_ARRAY_COUNT(kMxLegCollNames), name);
    case MX_K_LEGATTR:
        return mxLookupTable(kMxLegAttrNames, MX_ARRAY_COUNT(kMxLegAttrNames), name);
    case MX_K_NSMGR:
        return mxLookupTable(kMxNsMgrNames, MX_ARRAY_COUNT(kMxNsMgrNames), name);
    case MX_K_NSPREFIX:
        return mxLookupTable(kMxNsPrefixNames, MX_ARRAY_COUNT(kMxNsPrefixNames), name);
    case MX_K_XMLPARSER:
        return mxLookupTable(kMxXmlParserNames, MX_ARRAY_COUNT(kMxXmlParserNames), name);
    case MX_K_DSO:
        return mxLookupTable(kMxDsoNames, MX_ARRAY_COUNT(kMxDsoNames), name);
    case MX_K_SAXREADER:
        return mxLookupTable(kMxSaxReaderNames, MX_ARRAY_COUNT(kMxSaxReaderNames), name);
    case MX_K_SAXATTRS:
        return mxLookupTable(kMxSaxAttrsNames, MX_ARRAY_COUNT(kMxSaxAttrsNames), name);
    case MX_K_SAXLOC:
        return mxLookupTable(kMxSaxLocNames, MX_ARRAY_COUNT(kMxSaxLocNames), name);
    default:
        return MX_DID_NONE;
    }
}

// ===========================================================================
// DOM Invoke helpers
// ===========================================================================

static void mxSetObjTake(VARIANT* r, MxObj* o) {
    if (!r) { if (o) mxRelease(o); return; }
    VariantInit(r);
    r->vt = VT_DISPATCH;
    r->pdispVal = o ? (IDispatch*)o : NULL;
}

static MxNode* mxCloneNode(MxNode* n, int deep, MxDoc* doc) {
    if (!n) return NULL;
    MxNode* c = mxNewNode(n->ntype);
    if (!c) return NULL;
    if (n->name) c->name = mxDup(n->name);
    if (n->value) c->value = mxDup(n->value);
    if (n->nsuri) c->nsuri = mxDup(n->nsuri);
    c->specified = n->specified;
    c->doc = doc;
    for (int i = 0; i < n->nattrs; i++) {
        MxNode* a = n->attrs[i];
        if (a) mxAttrSet(c, a->name ? a->name : L"", a->value ? a->value : L"", NULL);
    }
    if (deep) {
        for (int i = 0; i < n->nkids; i++) {
            MxNode* k = n->kids[i];
            if (!k) continue;
            MxNode* ck = mxCloneNode(k, 1, doc);
            if (ck) { mxNodeAppend(c, ck); mxRelease((MxObj*)ck); }
        }
    }
    return c;
}

static void mxCollectElements(MxNode* n, const wchar_t* tag, MxNodeList* list, int includeSelf) {
    if (!n) return;
    if (n->ntype == MX_N_ELEMENT) {
        if (includeSelf) {
            int match = 0;
            if (!tag || wcscmp(tag, L"*") == 0) match = 1;
            else if (n->name && wcscmp(n->name, tag) == 0) match = 1;
            else if (n->name && wcscmp(mxLocalName(n->name), tag) == 0) match = 1;
            if (match) mxListPush(list, n);
        }
    }
    for (int i = 0; i < n->nkids; i++) mxCollectElements(n->kids[i], tag, list, 1);
}

static void mxNormalizeNode(MxNode* n) {
    if (!n) return;
    int w = 0;
    for (int i = 0; i < n->nkids; i++) {
        MxNode* k = n->kids[i];
        if (k && k->ntype == MX_N_TEXT && k->value && k->value[0] == 0) {
            mxRelease((MxObj*)k);
            continue;
        }
        if (k && w > 0 && k->ntype == MX_N_TEXT && n->kids[w - 1]->ntype == MX_N_TEXT) {
            MxBuf b; mxBufInit(&b);
            mxBufPut(&b, n->kids[w - 1]->value ? n->kids[w - 1]->value : L"");
            mxBufPut(&b, k->value ? k->value : L"");
            mxSetStr(&n->kids[w - 1]->value, b.p ? b.p : L"");
            mxBufFree(&b);
            mxRelease((MxObj*)k);
            continue;
        }
        n->kids[w++] = k;
        if (k) mxNormalizeNode(k);
    }
    n->nkids = w;
}

static void mxNodeSetTextContent(MxNode* n, const wchar_t* s) {
    if (!n) return;
    if (n->ntype == MX_N_ELEMENT || n->ntype == MX_N_FRAGMENT || n->ntype == MX_N_DOCUMENT) {
        for (int i = 0; i < n->nkids; i++) {
            MxNode* k = n->kids[i];
            if (k) { k->parent = NULL; mxRelease((MxObj*)k); }
        }
        n->nkids = 0;
        if (s && s[0]) {
            MxNode* t = mxNodeNewStr(MX_N_TEXT, NULL, s);
            if (t) { t->doc = mxDocOfNode(n); mxNodeAppend(n, t); mxRelease((MxObj*)t); }
        }
    } else if (n->ntype == MX_N_ATTR || n->ntype == MX_N_TEXT || n->ntype == MX_N_CDATA ||
               n->ntype == MX_N_COMMENT || n->ntype == MX_N_PI) {
        mxNodeSetValue(n, s ? s : L"");
    }
}

static MxNodeList* mxMakeSelection(MxNode* context, const wchar_t* expr, MxDoc* doc) {
    MxNodeSet ns; mxNsInit(&ns);
    if (expr) mxXpSelect(context, expr, doc, NULL, &ns);
    MxNodeList* l = (MxNodeList*)mxNewObj(MX_K_SELECTION, sizeof(MxNodeList));
    if (!l) { mxNsFree(&ns); return NULL; }
    l->expr = mxDup(expr ? expr : L"");
    l->context = context;
    if (context) mxAddRef((MxObj*)context);
    for (int i = 0; i < ns.count; i++) mxListPush(l, ns.items[i]);
    mxNsFree(&ns);
    return l;
}

static void mxListReeval(MxNodeList* l) {
    if (!l) return;
    MxDoc* doc = l->context ? mxDocOfNode(l->context) : NULL;
    for (int i = 0; i < l->count; i++) if (l->items[i]) mxRelease((MxObj*)l->items[i]);
    l->count = 0;
    l->cursor = 0;
    if (l->context && l->expr && l->expr[0]) {
        MxNodeSet ns; mxNsInit(&ns);
        mxXpSelect(l->context, l->expr, doc, NULL, &ns);
        for (int i = 0; i < ns.count; i++) mxListPush(l, ns.items[i]);
        mxNsFree(&ns);
    }
}

static wchar_t* mxFetchUrlText(const wchar_t* url) {
    MxXhr* x = mxNewXhr(0);
    if (!x) return NULL;
    x->method = mxDup(L"GET");
    x->url = mxDup(url);
    x->opened = 1;
    int ok = mxXhrDoSend(x, NULL, 0, NULL);
    wchar_t* r = NULL;
    if (ok) r = mxDup(x->respText ? x->respText : L"");
    mxRelease((MxObj*)x);
    return r;
}

static int mxDocLoadVariant(MxDoc* d, VARIANT* src) {
    if (!d || !src) return 0;
    wchar_t* owned = NULL;
    const wchar_t* s = mxArgStr(src, &owned);
    if (!s) {
        void* obj = mxArgObj(src);
        if (obj && ((MxObj*)obj)->kind == MX_K_DOC) {
            wchar_t* xml = mxSerializeAlloc((MxNode*)obj);
            int ok = mxParseIntoDoc(d, xml);
            free(xml);
            if (owned) free(owned);
            return ok;
        }
        if (owned) free(owned);
        return 0;
    }
    wchar_t* text = NULL;
    if (mxStarts(s, L"http://") || mxStarts(s, L"https://")) {
        text = mxFetchUrlText(s);
    } else if (_wcsnicmp(s, L"res://", 6) == 0) {
        wchar_t rpath[4096];
        text = mxResToPath(s, rpath, 4096) ? mxReadFileText(rpath, NULL) : NULL;
    } else if (s[0] == L'<') {
        text = mxDup(s);
    } else {
        text = mxReadFileText(s, NULL);
    }
    mxSetStr(&d->url, s);
    if (text && d->async && (mxStarts(s, L"http://") || mxStarts(s, L"https://")))
        mxDocFireEvent(d, (DISPID)198);
    if (!text) {
        mxDocClearChildren(d);
        d->parsed = 0;
        mxDocSetReady(d, 4);
        mxDocSetParseError(d, (int)0x800C0005, L"The system cannot locate the resource specified.", s, L"", 0, 0, 0);
        if (owned) free(owned);
        return 0;
    }
    int ok = mxParseIntoDoc(d, text);
    free(text);
    if (owned) free(owned);
    return ok;
}

static int mxDocSaveVariant(MxDoc* d, VARIANT* dest) {
    if (!d || !dest) return 0;
    wchar_t* owned = NULL;
    const wchar_t* path = mxArgStr(dest, &owned);
    if (!path) { if (owned) free(owned); return 0; }
    wchar_t* xml = mxSerializeAlloc((MxNode*)d);
    MxBuf out; mxBufInit(&out);
    if (!(d->xmlDecl && d->xmlDecl[0])) mxBufPut(&out, L"<?xml version=\"1.0\"?>\r\n");
    if (xml) mxBufPut(&out, xml);
    int ok = mxWriteFileText(path, out.p ? out.p : L"");
    mxBufFree(&out);
    free(xml);
    if (owned) free(owned);
    return ok;
}

// b972: IXTLRuntime runtime helpers (exposed on native DOM nodes by real DIDs 187..195)
static int mxNodeFindPreorder(MxNode* n, MxNode* target, int* counter) {
    if (!n) return 0;
    if (n->ntype == MX_N_ELEMENT) {
        (*counter)++;
        if (n == target) return *counter;
    }
    for (int i = 0; i < n->nkids; i++) {
        int r = mxNodeFindPreorder(n->kids[i], target, counter);
        if (r) return r;
    }
    return 0;
}
static int mxNodePreorderIndex(MxNode* target) {
    if (!target) return 0;
    MxNode* root = target;
    while (root->parent) root = root->parent;
    int c = 0;
    return mxNodeFindPreorder(root, target, &c);
}
static int mxNodeDepthOf(MxNode* x) {
    int d = 0;
    if (!x) return 0;
    for (MxNode* p = x->parent; p; p = p->parent) d++;
    return d;
}
static int mxNodeChildNumberOf(MxNode* x) {
    if (!x || !x->parent) return 0;
    MxNode* p = x->parent;
    int n = 0;
    for (int i = 0; i < p->nkids; i++) {
        MxNode* k = p->kids[i];
        if (!k) continue;
        if (x->ntype == MX_N_ELEMENT) {
            if (k->ntype != MX_N_ELEMENT) continue;
            if (!mxEq(mxLocalName(k->name ? k->name : L""), mxLocalName(x->name ? x->name : L""))) continue;
        } else if (k->ntype != x->ntype) continue;
        n++;
        if (k == x) return n;
    }
    return 0;
}
static int mxNodeAbsChildNumber(MxNode* x) {
    if (!x || !x->parent) return 0;
    MxNode* p = x->parent;
    for (int i = 0; i < p->nkids; i++) if (p->kids[i] == x) return i + 1;
    return 0;
}
static int mxNodeAncestorChildNumber(MxNode* x, const wchar_t* name) {
    if (!x || !name || !*name) return 0;
    for (MxNode* p = x; p; p = p->parent) {
        if (p->ntype != MX_N_ELEMENT) continue;
        if (mxEq(mxLocalName(p->name ? p->name : L""), mxLocalName(name))) return mxNodeChildNumberOf(p);
    }
    return 0;
}
static wchar_t* mxFmtIntAlloc(int val, const wchar_t* fmt) {
    int width = 0;
    if (fmt) for (const wchar_t* q = fmt; *q; q++) if (*q >= L'0' && *q <= L'9') width++;
    if (width < 1) width = 1;
    if (width > 16) width = 16;
    wchar_t tmp[64];
    _snwprintf(tmp, 63, L"%0*d", width, val);
    tmp[63] = 0;
    return mxDup(tmp);
}
static wchar_t* mxFmtNumberAlloc(double v, const wchar_t* fmt) {
    if (!fmt) fmt = L"0";
    int percent = wcschr(fmt, L'%') != NULL;
    if (percent) v *= 100.0;
    const wchar_t* p = fmt;
    const wchar_t* cs = NULL;
    const wchar_t* ce = NULL;
    for (const wchar_t* q = p; *q; q++) {
        if (*q == L'#' || *q == L'0') { if (!cs) cs = q; ce = q + 1; }
        else if ((*q == L'.' || *q == L',') && cs) ce = q + 1;
    }
    if (!cs) cs = ce = p;
    wchar_t prefix[64]; wchar_t suffix[64];
    int pl = (int)(cs - p); if (pl > 63) pl = 63;
    for (int i = 0; i < pl; i++) prefix[i] = p[i];
    prefix[pl] = 0;
    int sl = (int)wcslen(ce); if (sl > 63) sl = 63;
    for (int i = 0; i < sl; i++) suffix[i] = ce[i];
    suffix[sl] = 0;
    int grouping = 0, dec = 0, minInt = 0, seenDot = 0;
    for (const wchar_t* q = cs; q < ce; q++) {
        if (*q == L'.') { seenDot = 1; continue; }
        if (!seenDot) { if (*q == L',') grouping = 1; else if (*q == L'0') minInt++; }
        else { if (*q == L'0' || *q == L'#') dec++; }
    }
    if (minInt < 1) minInt = 1;
    if (dec > 12) dec = 12;
    wchar_t num[160];
    _snwprintf(num, 159, L"%.*f", dec, v);
    num[159] = 0;
    int negFlag = 0;
    wchar_t* digits = num;
    if (digits[0] == L'-') { negFlag = 1; digits++; }
    wchar_t* dp = wcschr(digits, L'.');
    if (dp) *dp = 0;
    int ilen = (int)wcslen(digits);
    while (ilen < minInt && ilen < 60) {
        memmove(digits + 1, digits, (size_t)(ilen + 1) * sizeof(wchar_t));
        digits[0] = L'0';
        ilen++;
    }
    MxBuf out; mxBufInit(&out);
    if (negFlag) mxBufPut(&out, L"-");
    mxBufPut(&out, prefix);
    if (grouping) {
        for (int i = 0; i < ilen; i++) {
            if (i > 0 && (ilen - i) % 3 == 0) mxBufPutC(&out, L',');
            mxBufPutC(&out, digits[i]);
        }
    } else mxBufPut(&out, digits);
    if (dec > 0 && dp) {
        mxBufPutC(&out, L'.');
        for (const wchar_t* q = dp + 1; *q; q++) mxBufPutC(&out, *q);
    }
    mxBufPut(&out, suffix);
    wchar_t* res = mxDup(out.p ? out.p : L"");
    mxBufFree(&out);
    return res;
}
static wchar_t* mxFmtDateVariantAlloc(VARIANT* v, const wchar_t* fmt) {
    if (!v) return mxDup(L"");
    SYSTEMTIME st;
    memset(&st, 0, sizeof(st));
    int have = 0;
    if (v->vt == VT_DATE) { if (VariantTimeToSystemTime(v->date, &st)) have = 1; }
    else if (v->vt == VT_R8) { if (VariantTimeToSystemTime(v->dblVal, &st)) have = 1; }
    else if (v->vt == VT_BSTR && v->bstrVal) return mxDup(v->bstrVal);
    if (!have) return mxDup(L"");
    if (!fmt) fmt = L"yyyy-MM-dd";
    MxBuf out; mxBufInit(&out);
    for (const wchar_t* q = fmt; *q;) {
        if (q[0] == L'y' && q[1] == L'y' && q[2] == L'y' && q[3] == L'y') { wchar_t b[8]; _snwprintf(b, 7, L"%04d", st.wYear); mxBufPut(&out, b); q += 4; }
        else if (q[0] == L'y' && q[1] == L'y') { wchar_t b[8]; _snwprintf(b, 7, L"%02d", st.wYear % 100); mxBufPut(&out, b); q += 2; }
        else if (q[0] == L'M' && q[1] == L'M') { wchar_t b[8]; _snwprintf(b, 7, L"%02d", st.wMonth); mxBufPut(&out, b); q += 2; }
        else if (q[0] == L'M') { wchar_t b[8]; _snwprintf(b, 7, L"%d", st.wMonth); mxBufPut(&out, b); q += 1; }
        else if (q[0] == L'd' && q[1] == L'd') { wchar_t b[8]; _snwprintf(b, 7, L"%02d", st.wDay); mxBufPut(&out, b); q += 2; }
        else if (q[0] == L'd') { wchar_t b[8]; _snwprintf(b, 7, L"%d", st.wDay); mxBufPut(&out, b); q += 1; }
        else if (q[0] == L'H' && q[1] == L'H') { wchar_t b[8]; _snwprintf(b, 7, L"%02d", st.wHour); mxBufPut(&out, b); q += 2; }
        else if (q[0] == L'H') { wchar_t b[8]; _snwprintf(b, 7, L"%d", st.wHour); mxBufPut(&out, b); q += 1; }
        else if (q[0] == L'm' && q[1] == L'm') { wchar_t b[8]; _snwprintf(b, 7, L"%02d", st.wMinute); mxBufPut(&out, b); q += 2; }
        else if (q[0] == L'm') { wchar_t b[8]; _snwprintf(b, 7, L"%d", st.wMinute); mxBufPut(&out, b); q += 1; }
        else if (q[0] == L's' && q[1] == L's') { wchar_t b[8]; _snwprintf(b, 7, L"%02d", st.wSecond); mxBufPut(&out, b); q += 2; }
        else if (q[0] == L's') { wchar_t b[8]; _snwprintf(b, 7, L"%d", st.wSecond); mxBufPut(&out, b); q += 1; }
        else { mxBufPutC(&out, *q); q++; }
    }
    wchar_t* res = mxDup(out.p ? out.p : L"");
    mxBufFree(&out);
    return res;
}

// --- Node Invoke ---
static HRESULT mxInvokeNode(MxNode* n, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (!n) return DISP_E_MEMBERNOTFOUND;

    if (isPut) {
        VARIANT* v = mxPutVal(dp);
        switch (dispid) {
        case 3: // nodeValue
        case 24: // text
            if (n->ntype == MX_N_ATTR || n->ntype == MX_N_TEXT || n->ntype == MX_N_CDATA ||
                n->ntype == MX_N_COMMENT || n->ntype == MX_N_PI) {
                wchar_t* ow = NULL; const wchar_t* s = mxArgStr(v, &ow);
                mxNodeSetValue(n, s ? s : L"");
                if (ow) free(ow);
            } else if (dispid == 24) {
                wchar_t* ow = NULL; const wchar_t* s = mxArgStr(v, &ow);
                mxNodeSetTextContent(n, s ? s : L"");
                if (ow) free(ow);
            }
            return S_OK;
        case 109: // data
        case 120: // value
            if (n->ntype == MX_N_ATTR || n->ntype == MX_N_TEXT || n->ntype == MX_N_CDATA ||
                n->ntype == MX_N_COMMENT || n->ntype == MX_N_PI) {
                wchar_t* ow = NULL; const wchar_t* s = mxArgStr(v, &ow);
                mxNodeSetValue(n, s ? s : L"");
                if (ow) free(ow);
            }
            return S_OK;
        case 25: case 26:
            return S_OK;
        default:
            break;
        }
        return S_OK;
    }

    switch (dispid) {
    case 0: { // default member
        if (n->ntype == MX_N_ATTR) { mxSetBstr(result, n->value ? n->value : L""); return S_OK; }
        wchar_t* xml = mxSerializeAlloc(n);
        mxSetBstrTake(result, SysAllocString(xml ? xml : L""));
        free(xml);
        return S_OK;
    }
    case 2: mxSetBstr(result, mxNodeNameOf(n)); return S_OK;
    case 3: // nodeValue
        if (n->ntype == MX_N_ATTR || n->ntype == MX_N_TEXT || n->ntype == MX_N_CDATA ||
            n->ntype == MX_N_COMMENT || n->ntype == MX_N_PI)
            mxSetBstr(result, n->value ? n->value : L"");
        else
            mxSetNull(result);
        return S_OK;
    case 4: mxSetInt(result, n->ntype); return S_OK;
    case 6: { // parentNode
        MxNode* par = n->ntype == MX_N_ATTR ? NULL : n->parent;
        mxSetObj(result, par ? (MxObj*)par : NULL);
        return S_OK;
    }
    case 7: { // childNodes
        MxNodeList* l = mxNewNodeList(mxDocOfNode(n));
        if (l) {
            for (int i = 0; i < n->nkids; i++) mxListPush(l, n->kids[i]);
        }
        mxSetObjTake(result, (MxObj*)l);
        return S_OK;
    }
    case 8: mxSetObj(result, n->nkids > 0 ? (MxObj*)n->kids[0] : NULL); return S_OK;
    case 9: mxSetObj(result, n->nkids > 0 ? (MxObj*)n->kids[n->nkids - 1] : NULL); return S_OK;
    case 10: { // previousSibling
        MxNode* par = n->parent;
        MxNode* sib = NULL;
        if (par) { int idx = mxNodeIndexOf(par, n); if (idx > 0) sib = par->kids[idx - 1]; }
        mxSetObj(result, sib ? (MxObj*)sib : NULL);
        return S_OK;
    }
    case 11: { // nextSibling
        MxNode* par = n->parent;
        MxNode* sib = NULL;
        if (par) { int idx = mxNodeIndexOf(par, n); if (idx >= 0 && idx + 1 < par->nkids) sib = par->kids[idx + 1]; }
        mxSetObj(result, sib ? (MxObj*)sib : NULL);
        return S_OK;
    }
    case 12: // attributes
        if (n->ntype == MX_N_ELEMENT) mxSetObjTake(result, (MxObj*)mxNewAttrMap(n));
        else mxSetObj(result, NULL);
        return S_OK;
    case 18: { // ownerDocument
        if (n->ntype == MX_N_DOCUMENT) { mxSetObj(result, NULL); return S_OK; }
        MxDoc* d = mxDocOfNode(n);
        mxSetObj(result, d ? (MxObj*)d : NULL);
        return S_OK;
    }
    case 21: mxSetBstr(result, mxNodeTypeString(n->ntype)); return S_OK;
    case 22: mxSetBool(result, n->specified); return S_OK;
    case 23: mxSetNull(result); return S_OK;
    case 24: { // text
        if (n->ntype == MX_N_ATTR || n->ntype == MX_N_COMMENT || n->ntype == MX_N_PI) {
            mxSetBstr(result, n->value ? n->value : L"");
        } else {
            wchar_t* t = mxNodeTextAlloc(n);
            mxSetBstrTake(result, SysAllocString(t ? t : L""));
            free(t);
        }
        return S_OK;
    }
    case 25: case 26: mxSetNull(result); return S_OK;
    case 27: {
        wchar_t* xml = mxSerializeAlloc(n);
        mxSetBstrTake(result, SysAllocString(xml ? xml : L""));
        free(xml);
        return S_OK;
    }
    case 31: mxSetBool(result, -1); return S_OK;
    case 32: mxSetBstr(result, mxNodeNsUri(n)); return S_OK;
    case 33: { // prefix
        const wchar_t* nm = n->name ? n->name : L"";
        const wchar_t* c = wcschr(nm, L':');
        if (c) { wchar_t* p = mxDupN(nm, (int)(c - nm)); mxSetBstrTake(result, SysAllocString(p ? p : L"")); free(p); }
        else mxSetBstr(result, L"");
        return S_OK;
    }
    case 34: mxSetBstr(result, mxLocalName(n->name ? n->name : L"")); return S_OK;
    case 97: mxSetBstr(result, n->name ? n->name : L""); return S_OK; // tagName
    case 99: { // getAttribute
        VARIANT* a0 = mxArgAt(dp, 0);
        wchar_t* ow = NULL; const wchar_t* nm = mxArgStr(a0, &ow);
        MxNode* a = nm ? mxAttrFind(n, nm) : NULL;
        if (ow) free(ow);
        if (a) mxSetBstr(result, a->value ? a->value : L"");
        else mxSetNull(result);
        return S_OK;
    }
    case 100: { // setAttribute
        VARIANT* a0 = mxArgAt(dp, 0);
        VARIANT* a1 = mxArgAt(dp, 1);
        wchar_t* ow0 = NULL; wchar_t* ow1 = NULL;
        const wchar_t* nm = mxArgStr(a0, &ow0);
        const wchar_t* val = mxArgStr(a1, &ow1);
        if (nm) mxAttrSet(n, nm, val ? val : L"", NULL);
        if (ow0) free(ow0);
        if (ow1) free(ow1);
        mxSetEmpty(result);
        return S_OK;
    }
    case 101: { // removeAttribute
        VARIANT* a0 = mxArgAt(dp, 0);
        wchar_t* ow = NULL; const wchar_t* nm = mxArgStr(a0, &ow);
        if (nm) mxAttrRemove(n, nm);
        if (ow) free(ow);
        mxSetEmpty(result);
        return S_OK;
    }
    case 102: { // getAttributeNode
        VARIANT* a0 = mxArgAt(dp, 0);
        wchar_t* ow = NULL; const wchar_t* nm = mxArgStr(a0, &ow);
        MxNode* a = nm ? mxAttrFind(n, nm) : NULL;
        if (ow) free(ow);
        mxSetObj(result, a ? (MxObj*)a : NULL);
        return S_OK;
    }
    case 103: { // setAttributeNode
        MxNode* a = (MxNode*)mxArgObj(mxArgAt(dp, 0));
        if (!a || a->ntype != MX_N_ATTR) { mxSetObj(result, NULL); return S_OK; }
        MxNode* old = mxAttrFind(n, a->name ? a->name : L"");
        if (old) {
            mxAddRef((MxObj*)a);
            old->attrOwner = NULL;
            // replace in array
            for (int i = 0; i < n->nattrs; i++) {
                if (n->attrs[i] == old) { n->attrs[i] = a; break; }
            }
            a->attrOwner = n;
            a->doc = n->doc;
            mxSetObjTake(result, (MxObj*)old); // old ref from array transferred? old still has edge ref; take it
            return S_OK;
        }
        // append: we must hold a ref for edge; arg object has caller ref; use mxAttrSet-like
        if (n->nattrs >= n->acap) {
            int nc = n->acap ? n->acap * 2 : 4;
            MxNode** na = (MxNode**)realloc(n->attrs, (size_t)nc * sizeof(MxNode*));
            if (na) { n->attrs = na; n->acap = nc; }
        }
        if (n->nattrs < n->acap) {
            mxAddRef((MxObj*)a);
            a->attrOwner = n;
            a->doc = n->doc;
            n->attrs[n->nattrs++] = a;
        }
        mxSetObj(result, NULL);
        return S_OK;
    }
    case 104: { // removeAttributeNode
        MxNode* a = (MxNode*)mxArgObj(mxArgAt(dp, 0));
        if (a && n->ntype == MX_N_ELEMENT) {
            for (int i = 0; i < n->nattrs; i++) {
                if (n->attrs[i] == a) {
                    memmove(&n->attrs[i], &n->attrs[i + 1], (size_t)(n->nattrs - i - 1) * sizeof(MxNode*));
                    n->nattrs--;
                    a->attrOwner = NULL;
                    mxSetObjTake(result, (MxObj*)a); // transfer edge ref
                    return S_OK;
                }
            }
        }
        mxSetObj(result, NULL);
        return S_OK;
    }
    case 105: case 50: { // getElementsByTagName
        VARIANT* a0 = mxArgAt(dp, 0);
        wchar_t* ow = NULL; const wchar_t* tag = mxArgStr(a0, &ow);
        if (!tag) tag = L"*";
        MxNodeList* l = mxNewNodeList(mxDocOfNode(n));
        if (l) {
            if (n->ntype == MX_N_DOCUMENT) {
                for (int i = 0; i < n->nkids; i++) mxCollectElements(n->kids[i], tag, l, 1);
            } else {
                for (int i = 0; i < n->nkids; i++) mxCollectElements(n->kids[i], tag, l, 1);
            }
        }
        if (ow) free(ow);
        mxSetObjTake(result, (MxObj*)l);
        return S_OK;
    }
    case 106: mxNormalizeNode(n); mxSetEmpty(result); return S_OK;
    case 109: mxSetBstr(result, n->value ? n->value : L""); return S_OK; // data
    case 110: mxSetInt(result, n->value ? (int)wcslen(n->value) : 0); return S_OK; // length
    case 111: { // substringData(offset,count)
        int off = mxArgLong(mxArgAt(dp, 0), 0);
        int cnt = mxArgLong(mxArgAt(dp, 1), 0);
        const wchar_t* s = n->value ? n->value : L"";
        int len = (int)wcslen(s);
        if (off < 0) off = 0;
        if (cnt < 0) cnt = 0;
        if (off > len) off = len;
        if (off + cnt > len) cnt = len - off;
        wchar_t* sub = mxDupN(s + off, cnt);
        mxSetBstrTake(result, SysAllocString(sub ? sub : L""));
        free(sub);
        return S_OK;
    }
    case 112: { // appendData
        wchar_t* ow = NULL; const wchar_t* s = mxArgStr(mxArgAt(dp, 0), &ow);
        if (s) {
            MxBuf b; mxBufInit(&b);
            mxBufPut(&b, n->value ? n->value : L"");
            mxBufPut(&b, s);
            mxSetStr(&n->value, b.p ? b.p : L"");
            mxBufFree(&b);
        }
        if (ow) free(ow);
        mxSetEmpty(result);
        return S_OK;
    }
    case 113: { // insertData(offset,data)
        int off = mxArgLong(mxArgAt(dp, 0), 0);
        wchar_t* ow = NULL; const wchar_t* s = mxArgStr(mxArgAt(dp, 1), &ow);
        const wchar_t* cur = n->value ? n->value : L"";
        int len = (int)wcslen(cur);
        if (off < 0) off = 0;
        if (off > len) off = len;
        MxBuf b; mxBufInit(&b);
        mxBufPutN(&b, cur, off);
        mxBufPut(&b, s ? s : L"");
        mxBufPut(&b, cur + off);
        mxSetStr(&n->value, b.p ? b.p : L"");
        mxBufFree(&b);
        if (ow) free(ow);
        mxSetEmpty(result);
        return S_OK;
    }
    case 114: { // deleteData(offset,count)
        int off = mxArgLong(mxArgAt(dp, 0), 0);
        int cnt = mxArgLong(mxArgAt(dp, 1), 0);
        const wchar_t* cur = n->value ? n->value : L"";
        int len = (int)wcslen(cur);
        if (off < 0) off = 0;
        if (cnt < 0) cnt = 0;
        if (off > len) off = len;
        if (off + cnt > len) cnt = len - off;
        MxBuf b; mxBufInit(&b);
        mxBufPutN(&b, cur, off);
        mxBufPut(&b, cur + off + cnt);
        mxSetStr(&n->value, b.p ? b.p : L"");
        mxBufFree(&b);
        mxSetEmpty(result);
        return S_OK;
    }
    case 115: { // replaceData(offset,count,data)
        int off = mxArgLong(mxArgAt(dp, 0), 0);
        int cnt = mxArgLong(mxArgAt(dp, 1), 0);
        wchar_t* ow = NULL; const wchar_t* s = mxArgStr(mxArgAt(dp, 2), &ow);
        const wchar_t* cur = n->value ? n->value : L"";
        int len = (int)wcslen(cur);
        if (off < 0) off = 0;
        if (cnt < 0) cnt = 0;
        if (off > len) off = len;
        if (off + cnt > len) cnt = len - off;
        MxBuf b; mxBufInit(&b);
        mxBufPutN(&b, cur, off);
        mxBufPut(&b, s ? s : L"");
        mxBufPut(&b, cur + off + cnt);
        mxSetStr(&n->value, b.p ? b.p : L"");
        mxBufFree(&b);
        if (ow) free(ow);
        mxSetEmpty(result);
        return S_OK;
    }
    case 123: { // splitText(offset)
        int off = mxArgLong(mxArgAt(dp, 0), 0);
        const wchar_t* cur = n->value ? n->value : L"";
        int len = (int)wcslen(cur);
        if (off < 0) off = 0;
        if (off > len) off = len;
        wchar_t* rest = mxDup(cur + off);
        mxSetStr(&n->value, cur);
        if (n->value) n->value[off] = 0;
        MxNode* nt = mxNodeNewStr(n->ntype == MX_N_CDATA ? MX_N_CDATA : MX_N_TEXT, NULL, rest ? rest : L"");
        free(rest);
        if (nt) {
            nt->doc = n->doc;
            if (n->parent) {
                int idx = mxNodeIndexOf(n->parent, n);
                mxNodeInsert(n->parent, nt, idx >= 0 ? idx + 1 : -1);
                mxRelease((MxObj*)nt);   // edge ref held by parent; caller gets separate ref below
                mxAddRef((MxObj*)nt);
            }
        }
        mxSetObjTake(result, nt ? (MxObj*)nt : NULL);
        return S_OK;
    }
    case 118: case 131: mxSetBstr(result, n->name ? n->name : L""); return S_OK;
    case 120: mxSetBstr(result, n->value ? n->value : L""); return S_OK;
    case 127: mxSetBstr(result, n->name ? n->name : L""); return S_OK;
    case 132: case 133: mxSetObjTake(result, (MxObj*)mxNewAttrMap(NULL)); return S_OK;
    case 140: case 141: case 142: mxSetBstr(result, n->value ? n->value : L""); return S_OK;

    // --- Node methods ---
    case 13: { // insertBefore(newChild, refChild)
        MxNode* nc = (MxNode*)mxArgObj(mxArgAt(dp, 0));
        MxNode* ref = (MxNode*)mxArgObj(mxArgAt(dp, 1));
        if (nc) {
            if (nc->ntype == MX_N_FRAGMENT) {
                while (nc->nkids > 0) {
                    MxNode* k = nc->kids[0];
                    mxAddRef((MxObj*)k);
                    mxNodeDetach(k);
                    int pos = ref ? mxNodeIndexOf(n, ref) : n->nkids;
                    mxNodeInsert(n, k, pos < 0 ? n->nkids : pos);
                    mxRelease((MxObj*)k);
                }
                mxSetObj(result, (MxObj*)nc);
            } else {
                int pos = ref ? mxNodeIndexOf(n, ref) : n->nkids;
                if (pos < 0) pos = n->nkids;
                mxAddRef((MxObj*)nc);
                mxNodeInsert(n, nc, pos);
                mxSetObjTake(result, (MxObj*)nc);
            }
        } else mxSetObj(result, NULL);
        return S_OK;
    }
    case 14: { // replaceChild(newChild, oldChild)
        MxNode* nc = (MxNode*)mxArgObj(mxArgAt(dp, 0));
        MxNode* old = (MxNode*)mxArgObj(mxArgAt(dp, 1));
        if (nc && old) {
            int pos = mxNodeIndexOf(n, old);
            if (pos >= 0) {
                mxAddRef((MxObj*)old);
                mxAddRef((MxObj*)nc);
                mxNodeInsert(n, nc, pos);
                mxNodeDetach(old);
                mxSetObjTake(result, (MxObj*)old);
            } else mxSetObj(result, NULL);
        } else mxSetObj(result, NULL);
        return S_OK;
    }
    case 15: { // removeChild(child)
        MxNode* ch = (MxNode*)mxArgObj(mxArgAt(dp, 0));
        if (ch && ch->parent == n) {
            mxAddRef((MxObj*)ch);
            mxNodeDetach(ch);
            mxSetObjTake(result, (MxObj*)ch);
        } else mxSetObj(result, NULL);
        return S_OK;
    }
    case 16: { // appendChild(newChild)
        MxNode* nc = (MxNode*)mxArgObj(mxArgAt(dp, 0));
        if (nc) {
            if (nc->ntype == MX_N_FRAGMENT) {
                while (nc->nkids > 0) {
                    MxNode* k = nc->kids[0];
                    mxAddRef((MxObj*)k);
                    mxNodeDetach(k);
                    mxNodeAppend(n, k);
                    mxRelease((MxObj*)k);
                }
                mxSetObj(result, (MxObj*)nc);
            } else {
                mxAddRef((MxObj*)nc);
                mxNodeAppend(n, nc);
                mxSetObjTake(result, (MxObj*)nc);
            }
        } else mxSetObj(result, NULL);
        return S_OK;
    }
    case 17: mxSetBool(result, n->nkids > 0 ? -1 : 0); return S_OK;
    case 19: { // cloneNode(deep)
        int deep = mxArgBool(mxArgAt(dp, 0), 0);
        MxNode* c = mxCloneNode(n, deep, mxDocOfNode(n));
        mxSetObjTake(result, (MxObj*)c);
        return S_OK;
    }
    case 28: { // transformNode(stylesheet)
        MxNode* xsl = (MxNode*)mxArgObj(mxArgAt(dp, 0));
        wchar_t* out = mxTransformAlloc(n, xsl);
        mxSetBstrTake(result, SysAllocString(out ? out : L""));
        free(out);
        return S_OK;
    }
    case 29: { // selectNodes(expr)
        VARIANT* a0 = mxArgAt(dp, 0);
        wchar_t* ow = NULL; const wchar_t* expr = mxArgStr(a0, &ow);
        MxDoc* d = mxDocOfNode(n);
        MxNodeList* l = mxMakeSelection(n, expr ? expr : L"", d);
        if (ow) free(ow);
        mxSetObjTake(result, (MxObj*)l);
        return S_OK;
    }
    case 30: { // selectSingleNode(expr)
        VARIANT* a0 = mxArgAt(dp, 0);
        wchar_t* ow = NULL; const wchar_t* expr = mxArgStr(a0, &ow);
        MxDoc* d = mxDocOfNode(n);
        MxNodeSet ns; mxNsInit(&ns);
        if (expr) mxXpSelect(n, expr, d, NULL, &ns);
        MxNode* first = ns.count > 0 ? ns.items[0] : NULL;
        if (first) mxAddRef((MxObj*)first);
        mxNsFree(&ns);
        if (ow) free(ow);
        mxSetObjTake(result, (MxObj*)first);
        return S_OK;
    }
    case 35: { // transformNodeToObject(xsl, outObj)
        MxNode* xsl = (MxNode*)mxArgObj(mxArgAt(dp, 0));
        void* outObj = mxArgObj(mxArgAt(dp, 1));
        wchar_t* out = mxTransformAlloc(n, xsl);
        if (outObj && ((MxObj*)outObj)->kind == MX_K_DOC && out) {
            mxParseIntoDoc((MxDoc*)outObj, out);
        }
        free(out);
        mxSetEmpty(result);
        return S_OK;
    }
    // b972: IXTLRuntime methods (real DIDs 187..195)
    case 187: { // uniqueID(pNode)
        MxNode* t = (MxNode*)mxArgObj(mxArgAt(dp, 0));
        if (!t) t = n;
        int idx = mxNodePreorderIndex(t);
        wchar_t b[32];
        _snwprintf(b, 31, L"id%d", idx);
        b[31] = 0;
        mxSetBstr(result, b);
        return S_OK;
    }
    case 188: { // depth(pNode)
        MxNode* t = (MxNode*)mxArgObj(mxArgAt(dp, 0));
        if (!t) t = n;
        mxSetInt(result, mxNodeDepthOf(t));
        return S_OK;
    }
    case 189: { // childNumber(pNode)
        MxNode* t = (MxNode*)mxArgObj(mxArgAt(dp, 0));
        if (!t) t = n;
        mxSetInt(result, mxNodeChildNumberOf(t));
        return S_OK;
    }
    case 190: { // ancestorChildNumber(bstrNodeName, pNode)
        wchar_t* ow = NULL;
        const wchar_t* nm = mxArgStr(mxArgAt(dp, 0), &ow);
        MxNode* t = (MxNode*)mxArgObj(mxArgAt(dp, 1));
        if (!t) t = n;
        mxSetInt(result, mxNodeAncestorChildNumber(t, nm));
        if (ow) free(ow);
        return S_OK;
    }
    case 191: { // absoluteChildNumber(pNode)
        MxNode* t = (MxNode*)mxArgObj(mxArgAt(dp, 0));
        if (!t) t = n;
        mxSetInt(result, mxNodeAbsChildNumber(t));
        return S_OK;
    }
    case 192: { // formatIndex(lIndex, bstrFormat)
        int idx = mxArgLong(mxArgAt(dp, 0), 0);
        wchar_t* ow = NULL;
        const wchar_t* fmt = mxArgStr(mxArgAt(dp, 1), &ow);
        wchar_t* str = mxFmtIntAlloc(idx, fmt);
        if (ow) free(ow);
        mxSetBstrTake(result, SysAllocString(str ? str : L""));
        free(str);
        return S_OK;
    }
    case 193: { // formatNumber(dblNumber, bstrFormat)
        VARIANT* a0 = mxArgAt(dp, 0);
        double dv = 0.0;
        if (a0) {
            if (a0->vt == VT_R8) dv = a0->dblVal;
            else if (a0->vt == VT_I4) dv = (double)a0->lVal;
            else if (a0->vt == VT_I2) dv = (double)a0->iVal;
            else if (a0->vt == VT_BSTR) dv = wcstod(a0->bstrVal ? a0->bstrVal : L"", NULL);
        }
        wchar_t* ow = NULL;
        const wchar_t* fmt = mxArgStr(mxArgAt(dp, 1), &ow);
        wchar_t* str = mxFmtNumberAlloc(dv, fmt);
        if (ow) free(ow);
        mxSetBstrTake(result, SysAllocString(str ? str : L""));
        free(str);
        return S_OK;
    }
    case 194: case 195: { // formatDate/formatTime(varDate, bstrFormat, varDestLocale)
        VARIANT* a0 = mxArgAt(dp, 0);
        wchar_t* ow = NULL;
        const wchar_t* fmt = mxArgStr(mxArgAt(dp, 1), &ow);
        wchar_t* str = mxFmtDateVariantAlloc(a0, fmt);
        if (ow) free(ow);
        mxSetBstrTake(result, SysAllocString(str ? str : L""));
        free(str);
        return S_OK;
    }
    default:
        return DISP_E_MEMBERNOTFOUND;
    }
}

// --- Document Invoke ---
static HRESULT mxInvokeDoc(MxDoc* d, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) {
        VARIANT* v = mxPutVal(dp);
        switch (dispid) {
        case 40: { // documentElement =
            MxNode* nr = (MxNode*)mxArgObj(v);
            if (nr && nr->ntype == MX_N_ELEMENT) {
                // remove existing root(s)
                for (int i = ((MxNode*)d)->nkids - 1; i >= 0; i--) {
                    MxNode* k = ((MxNode*)d)->kids[i];
                    if (k && k->ntype == MX_N_ELEMENT) mxNodeDetach(k);
                }
                mxAddRef((MxObj*)nr);
                mxNodeAppend((MxNode*)d, nr);
                mxRelease((MxObj*)nr);
            }
            return S_OK;
        }
        case 61: d->async = mxArgBool(v, 0); return S_OK;
        case 65: d->validateOnParse = mxArgBool(v, 0); return S_OK;
        case 66: d->resolveExternals = mxArgBool(v, 0); return S_OK;
        case 67: d->preserveWhiteSpace = mxArgBool(v, 0); return S_OK;
        case 68: case 69: case 70: {
            void* o = mxArgObj(v);
            MxObj** slot = (dispid == 68) ? &d->onreadystatechange : (dispid == 69) ? &d->ondataavailable : &d->ontransformnode;
            if (*slot) { MxObj* old = *slot; *slot = NULL; old->persistent = 0; old->ref = 0; mxFreeObj(old); }
            if (o && ((MxObj*)o)->kind == MX_K_DOC) { /* not typical; store nothing */ }
            return S_OK;
        }
        case 202: { // schemas =
            void* o = mxArgObj(v);
            if (o && (((MxObj*)o)->kind == MX_K_SCHEMA)) {
                MxSchema* src = (MxSchema*)o;
                MxSchema* dst = mxDocEnsureSchema(d, 1);
                for (int i = 0; i < dst->count; i++) { free(dst->entries[i].ns); if (dst->entries[i].node) mxRelease((MxObj*)dst->entries[i].node); }
                dst->count = 0;
                for (int i = 0; i < src->count && dst->count < 64; i++) {
                    dst->entries[dst->count].ns = mxDup(src->entries[i].ns);
                    dst->entries[dst->count].node = src->entries[i].node;
                    if (dst->entries[dst->count].node) mxAddRef((MxObj*)dst->entries[dst->count].node);
                    dst->count++;
                }
            }
            return S_OK;
        }
        default:
            break;
        }
        // delegate node setters (nodeValue/text)
        return mxInvokeNode((MxNode*)d, dispid, flags, dp, result);
    }

    switch (dispid) {
    case 38: { // doctype
        MxNode* dt = NULL;
        for (int i = 0; i < ((MxNode*)d)->nkids; i++)
            if (((MxNode*)d)->kids[i]->ntype == MX_N_DOCTYPE) { dt = ((MxNode*)d)->kids[i]; break; }
        mxSetObj(result, dt ? (MxObj*)dt : NULL);
        return S_OK;
    }
    case 39: mxSetObj(result, (MxObj*)mxDocEnsureImpl(d)); return S_OK;
    case 40: { // documentElement
        MxNode* root = NULL;
        for (int i = 0; i < ((MxNode*)d)->nkids; i++)
            if (((MxNode*)d)->kids[i]->ntype == MX_N_ELEMENT) { root = ((MxNode*)d)->kids[i]; break; }
        mxSetObj(result, root ? (MxObj*)root : NULL);
        return S_OK;
    }
    case 41: { // createElement
        wchar_t* ow = NULL; const wchar_t* nm = mxArgStr(mxArgAt(dp, 0), &ow);
        MxNode* el = mxNodeNewStr(MX_N_ELEMENT, nm ? nm : L"", NULL);
        if (el) el->doc = d;
        if (ow) free(ow);
        mxSetObjTake(result, (MxObj*)el);
        return S_OK;
    }
    case 42: { MxNode* n = mxNewNode(MX_N_FRAGMENT); if (n) n->doc = d; mxSetObjTake(result, (MxObj*)n); return S_OK; }
    case 43: case 44: case 45: { // createTextNode / createComment / createCDATASection
        wchar_t* ow = NULL; const wchar_t* s = mxArgStr(mxArgAt(dp, 0), &ow);
        int t = (dispid == 43) ? MX_N_TEXT : (dispid == 44) ? MX_N_COMMENT : MX_N_CDATA;
        MxNode* n = mxNodeNewStr(t, NULL, s ? s : L"");
        if (n) n->doc = d;
        if (ow) free(ow);
        mxSetObjTake(result, (MxObj*)n);
        return S_OK;
    }
    case 46: { // createProcessingInstruction(target, data)
        wchar_t* ow0 = NULL; wchar_t* ow1 = NULL;
        const wchar_t* t = mxArgStr(mxArgAt(dp, 0), &ow0);
        const wchar_t* s = mxArgStr(mxArgAt(dp, 1), &ow1);
        MxNode* n = mxNodeNewStr(MX_N_PI, t ? t : L"", s ? s : L"");
        if (n) n->doc = d;
        if (ow0) free(ow0);
        if (ow1) free(ow1);
        mxSetObjTake(result, (MxObj*)n);
        return S_OK;
    }
    case 47: { // createAttribute
        wchar_t* ow = NULL; const wchar_t* nm = mxArgStr(mxArgAt(dp, 0), &ow);
        MxNode* a = mxNodeNewStr(MX_N_ATTR, nm ? nm : L"", L"");
        if (a) a->doc = d;
        if (ow) free(ow);
        mxSetObjTake(result, (MxObj*)a);
        return S_OK;
    }
    case 49: { // createEntityReference
        wchar_t* ow = NULL; const wchar_t* nm = mxArgStr(mxArgAt(dp, 0), &ow);
        MxNode* n = mxNodeNewStr(MX_N_ENTITYREF, nm ? nm : L"", NULL);
        if (n) n->doc = d;
        if (ow) free(ow);
        mxSetObjTake(result, (MxObj*)n);
        return S_OK;
    }
    case 50: case 105: { // getElementsByTagName
        wchar_t* ow = NULL; const wchar_t* tag = mxArgStr(mxArgAt(dp, 0), &ow);
        if (!tag) tag = L"*";
        MxNodeList* l = mxNewNodeList(d);
        if (l) {
            for (int i = 0; i < ((MxNode*)d)->nkids; i++)
                mxCollectElements(((MxNode*)d)->kids[i], tag, l, 1);
        }
        if (ow) free(ow);
        mxSetObjTake(result, (MxObj*)l);
        return S_OK;
    }
    case 54: { // createNode(type, name, namespaceURI)
        VARIANT* a0 = mxArgAt(dp, 0);
        wchar_t* ow0 = NULL; wchar_t* ow1 = NULL;
        const wchar_t* nm = mxArgStr(mxArgAt(dp, 1), &ow1);
        const wchar_t* ns = mxArgStr(mxArgAt(dp, 2), &ow0);
        int ntype = 1;
        if (a0 && a0->vt == VT_BSTR && a0->bstrVal) {
            if (_wcsicmp(a0->bstrVal, L"element") == 0) ntype = MX_N_ELEMENT;
            else if (_wcsicmp(a0->bstrVal, L"attribute") == 0) ntype = MX_N_ATTR;
            else if (_wcsicmp(a0->bstrVal, L"text") == 0) ntype = MX_N_TEXT;
            else if (_wcsicmp(a0->bstrVal, L"cdatasection") == 0) ntype = MX_N_CDATA;
            else if (_wcsicmp(a0->bstrVal, L"comment") == 0) ntype = MX_N_COMMENT;
            else if (_wcsicmp(a0->bstrVal, L"processinginstruction") == 0) ntype = MX_N_PI;
            else if (_wcsicmp(a0->bstrVal, L"documentfragment") == 0) ntype = MX_N_FRAGMENT;
            else if (_wcsicmp(a0->bstrVal, L"entityreference") == 0) ntype = MX_N_ENTITYREF;
        } else if (a0) {
            ntype = mxArgLong(a0, 1);
            if (ntype < 1 || ntype > 12) ntype = 1;
        }
        MxNode* n = mxNodeNewStr(ntype, nm ? nm : L"", NULL);
        if (n) {
            n->doc = d;
            if (ns && ns[0]) n->nsuri = mxDup(ns);
        }
        if (ow0) free(ow0);
        if (ow1) free(ow1);
        mxSetObjTake(result, (MxObj*)n);
        return S_OK;
    }
    case 56: { // nodeFromID
        wchar_t* ow = NULL; const wchar_t* id = mxArgStr(mxArgAt(dp, 0), &ow);
        MxNode* hit = NULL;
        if (id) {
            MxNodeSet ns; mxNsInit(&ns);
            mxCollectDesc((MxNode*)d, &ns, 0, 1);
            for (int i = 0; i < ns.count; i++) {
                MxNode* el = ns.items[i];
                if (el->ntype != MX_N_ELEMENT) continue;
                MxNode* a = mxAttrFind(el, L"id");
                if (!a) a = mxAttrFind(el, L"ID");
                if (a && a->value && wcscmp(a->value, id) == 0) { hit = el; break; }
            }
            mxNsFree(&ns);
        }
        if (ow) free(ow);
        mxSetObj(result, hit ? (MxObj*)hit : NULL);
        return S_OK;
    }
    case 58: { // load(source)
        int ok = mxDocLoadVariant(d, mxArgAt(dp, 0));
        mxSetBool(result, ok ? -1 : 0);
        return S_OK;
    }
    case 59: mxSetObj(result, (MxObj*)mxDocEnsureParseErr(d)); return S_OK;
    case 60: mxSetBstr(result, d->url ? d->url : L""); return S_OK;
    case 61: mxSetBool(result, d->async ? -1 : 0); return S_OK;
    case 62: mxSetEmpty(result); return S_OK; // abort
    case 63: { // loadXML
        wchar_t* ow = NULL; const wchar_t* s = mxArgStr(mxArgAt(dp, 0), &ow);
        int ok = 0;
        if (s) {
            mxSetStr(&d->url, L"");
            ok = mxParseIntoDoc(d, s);
        }
        if (ow) free(ow);
        mxSetBool(result, ok ? -1 : 0);
        return S_OK;
    }
    case 64: { // save
        int ok = mxDocSaveVariant(d, mxArgAt(dp, 0));
        (void)ok;
        mxSetEmpty(result);
        return S_OK;
    }
    case 65: mxSetBool(result, d->validateOnParse ? -1 : 0); return S_OK;
    case 66: mxSetBool(result, d->resolveExternals ? -1 : 0); return S_OK;
    case 67: mxSetBool(result, d->preserveWhiteSpace ? -1 : 0); return S_OK;
    case 68: case 69: case 70: mxSetObj(result, NULL); return S_OK;
    case 201: mxSetObj(result, (MxObj*)mxDocEnsureSchema(d, 0)); return S_OK;
    case 202: mxSetObj(result, (MxObj*)mxDocEnsureSchema(d, 1)); return S_OK;
    case 203: { // validate (against attached schema cache)
        mxDocValidateSchema(d);
        mxSetObj(result, (MxObj*)mxDocEnsureParseErr(d));
        return S_OK;
    }
    case 208: { // validateNode(node)
        void* obj = mxArgObj(mxArgAt(dp, 0));
        MxNode* node = NULL;
        if (obj) {
            int k = ((MxObj*)obj)->kind;
            if (k == MX_K_NODE || k == MX_K_DOC || k == MX_K_LEGELEM || k == MX_K_LEGDOC) node = (MxNode*)obj;
        }
        mxDocValidateNode(d, node);
        mxSetObj(result, (MxObj*)mxDocEnsureParseErr(d));
        return S_OK;
    }
    case 204: { // setProperty(name, value)
        wchar_t* ow0 = NULL; wchar_t* ow1 = NULL;
        const wchar_t* nm = mxArgStr(mxArgAt(dp, 0), &ow0);
        const wchar_t* val = mxArgStr(mxArgAt(dp, 1), &ow1);
        if (nm) {
            if (_wcsicmp(nm, L"SelectionNamespaces") == 0) mxSetStr(&d->selNamespaces, val ? val : L"");
            else if (_wcsicmp(nm, L"SelectionLanguage") == 0) mxSetStr(&d->selLanguage, val ? val : L"XPath");
        }
        if (ow0) free(ow0);
        if (ow1) free(ow1);
        mxSetEmpty(result);
        return S_OK;
    }
    case 205: { // getProperty(name)
        wchar_t* ow = NULL; const wchar_t* nm = mxArgStr(mxArgAt(dp, 0), &ow);
        if (nm && _wcsicmp(nm, L"SelectionNamespaces") == 0) mxSetBstr(result, d->selNamespaces ? d->selNamespaces : L"");
        else if (nm && _wcsicmp(nm, L"SelectionLanguage") == 0) mxSetBstr(result, d->selLanguage ? d->selLanguage : L"XPath");
        else mxSetEmpty(result);
        if (ow) free(ow);
        return S_OK;
    }
    case 209: { // importNode(node, deep)
        MxNode* src = (MxNode*)mxArgObj(mxArgAt(dp, 0));
        int deep = mxArgBool(mxArgAt(dp, 1), 0);
        MxNode* c = src ? mxCloneNode(src, deep, d) : NULL;
        mxSetObjTake(result, (MxObj*)c);
        return S_OK;
    }
    case -525: mxSetInt(result, d->readyState); return S_OK;
    default:
        return mxInvokeNode((MxNode*)d, dispid, flags, dp, result);
    }
}

// ===========================================================================
// Invoke: NodeList / AttrMap / ParseError / ErrCol / Schema / Impl / Writer
// ===========================================================================

static int mxNsContainsNode(MxNodeList* l, MxNode* n);

static HRESULT mxInvokeNodeList(MxNodeList* l, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) {
        VARIANT* v = mxPutVal(dp);
        if (dispid == 81) { // expr =
            wchar_t* ow = NULL; const wchar_t* s = mxArgStr(v, &ow);
            mxSetStr(&l->expr, s ? s : L"");
            if (ow) free(ow);
            if (l->context) mxListReeval(l);
            return S_OK;
        }
        if (dispid == 82) { // context =
            MxNode* c = (MxNode*)mxArgObj(v);
            if (l->context) mxRelease((MxObj*)l->context);
            l->context = c;
            if (c) mxAddRef((MxObj*)c);
            mxListReeval(l);
            return S_OK;
        }
        return S_OK;
    }
    switch (dispid) {
    case 0: { // item(index)
        int idx = mxArgLong(mxArgAt(dp, 0), 0);
        if (idx < 0 || idx >= l->count) { mxSetObj(result, NULL); return S_OK; }
        mxSetObj(result, (MxObj*)l->items[idx]);
        return S_OK;
    }
    case 74: mxSetInt(result, l->count); return S_OK;
    case 76: { // nextNode
        if (l->cursor < 0) l->cursor = 0;
        if (l->cursor >= l->count) { mxSetObj(result, NULL); return S_OK; }
        MxNode* n = l->items[l->cursor++];
        mxSetObj(result, n ? (MxObj*)n : NULL);
        return S_OK;
    }
    case 77: l->cursor = 0; mxSetEmpty(result); return S_OK;
    case 81: mxSetBstr(result, l->expr ? l->expr : L""); return S_OK;
    case 82: mxSetObj(result, l->context ? (MxObj*)l->context : NULL); return S_OK;
    case 83: { // peekNode
        if (l->cursor < 0) l->cursor = 0;
        MxNode* n = (l->cursor < l->count) ? l->items[l->cursor] : NULL;
        mxSetObj(result, n ? (MxObj*)n : NULL);
        return S_OK;
    }
    case 84: { // matches(pNode)
        MxNode* n = (MxNode*)mxArgObj(mxArgAt(dp, 0));
        if (n && mxNsContainsNode(l, n)) mxSetObj(result, (MxObj*)n);
        else mxSetObj(result, NULL);
        return S_OK;
    }
    case 85: { // removeNext
        if (l->cursor < 0) l->cursor = 0;
        if (l->cursor >= l->count) { mxSetObj(result, NULL); return S_OK; }
        MxNode* n = l->items[l->cursor];
        // remove from list
        mxAddRef((MxObj*)n);
        for (int i = l->cursor; i < l->count - 1; i++) l->items[i] = l->items[i + 1];
        l->count--;
        if (n && n->parent) mxNodeDetach(n);
        mxSetObjTake(result, (MxObj*)n);
        return S_OK;
    }
    case 86: { // removeAll
        for (int i = 0; i < l->count; i++) {
            MxNode* n = l->items[i];
            if (n && n->parent) mxNodeDetach(n);
            if (n) mxRelease((MxObj*)n);
            l->items[i] = NULL;
        }
        l->count = 0;
        l->cursor = 0;
        mxSetEmpty(result);
        return S_OK;
    }
    case 87: { // clone
        MxNodeList* c = (MxNodeList*)mxNewObj(MX_K_SELECTION, sizeof(MxNodeList));
        if (c) {
            c->expr = mxDup(l->expr ? l->expr : L"");
            c->context = l->context;
            if (c->context) mxAddRef((MxObj*)c->context);
            for (int i = 0; i < l->count; i++) mxListPush(c, l->items[i]);
            c->cursor = l->cursor;
        }
        mxSetObjTake(result, (MxObj*)c);
        return S_OK;
    }
    case 88: { // getProperty
        MxDoc* d = l->context ? mxDocOfNode(l->context) : NULL;
        wchar_t* ow = NULL; const wchar_t* nm = mxArgStr(mxArgAt(dp, 0), &ow);
        if (d && nm && _wcsicmp(nm, L"SelectionNamespaces") == 0) mxSetBstr(result, d->selNamespaces ? d->selNamespaces : L"");
        else mxSetEmpty(result);
        if (ow) free(ow);
        return S_OK;
    }
    case 89: { // setProperty
        MxDoc* d = l->context ? mxDocOfNode(l->context) : NULL;
        wchar_t* ow0 = NULL; wchar_t* ow1 = NULL;
        const wchar_t* nm = mxArgStr(mxArgAt(dp, 0), &ow0);
        const wchar_t* val = mxArgStr(mxArgAt(dp, 1), &ow1);
        if (d && nm && _wcsicmp(nm, L"SelectionNamespaces") == 0) mxSetStr(&d->selNamespaces, val ? val : L"");
        if (ow0) free(ow0);
        if (ow1) free(ow1);
        mxSetEmpty(result);
        return S_OK;
    }
    case -4: return mxEnumFromNodeList(l, result);
    default:
        return DISP_E_MEMBERNOTFOUND;
    }
}

static int mxNsContainsNode(MxNodeList* l, MxNode* n) {
    for (int i = 0; i < l->count; i++) if (l->items[i] == n) return 1;
    return 0;
}

static HRESULT mxInvokeAttrMap(MxAttrMap* m, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    MxNode* elem = m->elem;
    int n = (elem && elem->ntype == MX_N_ELEMENT) ? elem->nattrs : 0;
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) {
        if (dispid == 84 && elem) { // setNamedItem(newItem)
            MxNode* a = (MxNode*)mxArgObj(mxPutVal(dp));
            if (a && a->ntype == MX_N_ATTR) {
                MxNode* old = mxAttrFind(elem, a->name ? a->name : L"");
                if (old) {
                    mxSetStr(&old->value, a->value ? a->value : L"");
                } else {
                    mxAttrSet(elem, a->name ? a->name : L"", a->value ? a->value : L"", NULL);
                }
            }
        }
        return S_OK;
    }
    switch (dispid) {
    case 0: { // item(index)
        int idx = mxArgLong(mxArgAt(dp, 0), 0);
        MxNode* a = (elem && idx >= 0 && idx < n) ? elem->attrs[idx] : NULL;
        mxSetObj(result, a ? (MxObj*)a : NULL);
        return S_OK;
    }
    case 74: mxSetInt(result, n); return S_OK;
    case 83: { // getNamedItem(name)
        wchar_t* ow = NULL; const wchar_t* nm = mxArgStr(mxArgAt(dp, 0), &ow);
        MxNode* a = (elem && nm) ? mxAttrFind(elem, nm) : NULL;
        if (ow) free(ow);
        mxSetObj(result, a ? (MxObj*)a : NULL);
        return S_OK;
    }
    case 84: { // setNamedItem(newItem)
        MxNode* a = (MxNode*)mxArgObj(mxArgAt(dp, 0));
        if (elem && a && a->ntype == MX_N_ATTR) {
            MxNode* old = mxAttrFind(elem, a->name ? a->name : L"");
            if (old) {
                mxSetStr(&old->value, a->value ? a->value : L"");
                mxSetObj(result, (MxObj*)old);
            } else {
                mxAttrSet(elem, a->name ? a->name : L"", a->value ? a->value : L"", NULL);
                mxSetObj(result, NULL);
            }
        } else mxSetObj(result, NULL);
        return S_OK;
    }
    case 85: { // removeNamedItem(name)
        wchar_t* ow = NULL; const wchar_t* nm = mxArgStr(mxArgAt(dp, 0), &ow);
        MxNode* a = (elem && nm) ? mxAttrFind(elem, nm) : NULL;
        if (a) {
            mxAddRef((MxObj*)a);
            mxAttrRemove(elem, nm);
            mxSetObjTake(result, (MxObj*)a);
        } else mxSetObj(result, NULL);
        if (ow) free(ow);
        return S_OK;
    }
    case 87: { // getQualifiedItem(baseName, ns)
        wchar_t* ow0 = NULL; wchar_t* ow1 = NULL;
        const wchar_t* nm = mxArgStr(mxArgAt(dp, 0), &ow0);
        const wchar_t* ns = mxArgStr(mxArgAt(dp, 1), &ow1);
        MxNode* hit = NULL;
        if (elem && nm) {
            for (int i = 0; i < elem->nattrs; i++) {
                MxNode* a = elem->attrs[i];
                if (!a || !a->name) continue;
                int nameOk = (_wcsicmp(a->name, nm) == 0) || (_wcsicmp(mxLocalName(a->name), nm) == 0);
                if (!nameOk) continue;
                if (ns && ns[0] && _wcsicmp(mxNodeNsUri(a), ns) != 0) continue;
                hit = a; break;
            }
        }
        if (ow0) free(ow0);
        if (ow1) free(ow1);
        mxSetObj(result, hit ? (MxObj*)hit : NULL);
        return S_OK;
    }
    case 88: { // removeQualifiedItem
        wchar_t* ow0 = NULL; wchar_t* ow1 = NULL;
        const wchar_t* nm = mxArgStr(mxArgAt(dp, 0), &ow0);
        const wchar_t* ns = mxArgStr(mxArgAt(dp, 1), &ow1);
        MxNode* hit = NULL;
        if (elem && nm) {
            for (int i = 0; i < elem->nattrs; i++) {
                MxNode* a = elem->attrs[i];
                if (!a || !a->name) continue;
                int nameOk = (_wcsicmp(a->name, nm) == 0) || (_wcsicmp(mxLocalName(a->name), nm) == 0);
                if (!nameOk) continue;
                if (ns && ns[0] && _wcsicmp(mxNodeNsUri(a), ns) != 0) continue;
                hit = a; break;
            }
            if (hit) {
                mxAddRef((MxObj*)hit);
                mxAttrRemove(elem, hit->name ? hit->name : L"");
                mxSetObjTake(result, (MxObj*)hit);
                if (ow0) free(ow0);
                if (ow1) free(ow1);
                return S_OK;
            }
        }
        if (ow0) free(ow0);
        if (ow1) free(ow1);
        mxSetObj(result, NULL);
        return S_OK;
    }
    case 89: { // nextNode
        if (m->cursor < 0) m->cursor = 0;
        if (m->cursor >= n) { mxSetObj(result, NULL); return S_OK; }
        MxNode* a = elem->attrs[m->cursor++];
        mxSetObj(result, a ? (MxObj*)a : NULL);
        return S_OK;
    }
    case 90: m->cursor = 0; mxSetEmpty(result); return S_OK;
    case -4: return mxEnumFromAttrMap(m, result);
    default:
        return DISP_E_MEMBERNOTFOUND;
    }
}

static HRESULT mxInvokeParseErr(MxParseErr* e, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    (void)flags;
    switch (dispid) {
    case 0: mxSetInt(result, e->errorCode); return S_OK;
    case 179: mxSetBstr(result, e->url ? e->url : L""); return S_OK;
    case 180: mxSetBstr(result, e->reason ? e->reason : L""); return S_OK;
    case 181: mxSetBstr(result, e->srcText ? e->srcText : L""); return S_OK;
    case 182: mxSetInt(result, e->line); return S_OK;
    case 183: mxSetInt(result, e->linepos); return S_OK;
    case 184: mxSetInt(result, e->filepos); return S_OK;
    case 187: { // allErrors
        MxErrCol* c = e->doc && mxDocAlive(e->doc) ? mxDocEnsureErrCol(e->doc) : NULL;
        mxSetObj(result, c ? (MxObj*)c : NULL);
        return S_OK;
    }
    case 188: { // errorParameters(index)
        int idx = mxArgLong(mxArgAt(dp, 0), 0);
        if (idx >= 0 && idx < e->nparams) mxSetBstr(result, e->params[idx] ? e->params[idx] : L"");
        else mxSetBstr(result, L"");
        return S_OK;
    }
    case 189: mxSetInt(result, e->nparams); return S_OK;
    case 190: mxSetBstr(result, e->errorXPath ? e->errorXPath : L""); return S_OK;
    default: return DISP_E_MEMBERNOTFOUND;
    }
}

static HRESULT mxInvokeErrCol(MxErrCol* c, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    (void)flags; (void)dp;
    MxDoc* d = (c->doc && mxDocAlive(c->doc)) ? c->doc : NULL;
    int has = (d && d->parseError && ((MxParseErr*)d->parseError)->errorCode != 0);
    switch (dispid) {
    case 0: {
        int idx = mxArgLong(mxArgAt(dp, 0), 0);
        if (has && idx == 0) mxSetObj(result, d->parseError);
        else mxSetObj(result, NULL);
        return S_OK;
    }
    case 193: mxSetInt(result, has ? 1 : 0); return S_OK;
    case 194: { // next
        if (has && c->cursor == 0) { c->cursor = 1; mxSetObj(result, d->parseError); }
        else mxSetObj(result, NULL);
        return S_OK;
    }
    case 195: c->cursor = 0; mxSetEmpty(result); return S_OK;
    case -4: {
        MxEnum* en = mxEnumNew(has ? 1 : 0);
        if (en && has) {
            en->items[0].vt = VT_DISPATCH;
            en->items[0].pdispVal = (IDispatch*)d->parseError;
            mxAddRef(d->parseError);
        }
        mxSetEnumResult(result, (IEnumVARIANT*)en);
        return S_OK;
    }
    default: return DISP_E_MEMBERNOTFOUND;
    }
}


// ===========================================================================
// b971: ISchema* object model + minimal XSD validation
// ===========================================================================

#define MX_SOM_SCHEMA 4096
#define MX_SOM_ATTRIBUTE 4097
#define MX_SOM_ATTRIBUTEGROUP 4098
#define MX_SOM_NOTATION 4099
#define MX_SOM_KEY 4353
#define MX_SOM_KEYREF 4354
#define MX_SOM_UNIQUE 4355
#define MX_SOM_SIMPLETYPE 8704
#define MX_SOM_COMPLEXTYPE 9216
#define MX_SOM_ANY 16385
#define MX_SOM_ANYATTRIBUTE 16386
#define MX_SOM_ELEMENT 16387
#define MX_SOM_GROUP 16640
#define MX_SOM_ALL 16641
#define MX_SOM_CHOICE 16642
#define MX_SOM_SEQUENCE 16643

typedef struct MxBuiltin { const wchar_t* name; int som; int vt; } MxBuiltin;
// vt: 0 anyType, 1 string, 2 integer, 3 decimal, 4 bool, 5 float, 6 date
static const MxBuiltin kMxBuiltins[] = {
    { L"string", 8485, 1 }, { L"normalizedString", 8480, 1 }, { L"token", 8487, 1 }, { L"anyURI", 8450, 1 },
    { L"boolean", 8452, 4 }, { L"decimal", 8457, 3 }, { L"float", 8462, 5 }, { L"double", 8458, 5 },
    { L"integer", 8468, 2 }, { L"int", 8467, 2 }, { L"long", 8470, 2 }, { L"short", 8484, 2 },
    { L"byte", 8453, 2 }, { L"positiveInteger", 8482, 2 }, { L"nonNegativeInteger", 8478, 2 },
    { L"negativeInteger", 8475, 2 }, { L"nonPositiveInteger", 8479, 2 }, { L"unsignedInt", 8489, 2 },
    { L"unsignedLong", 8490, 2 }, { L"unsignedShort", 8491, 2 }, { L"unsignedByte", 8488, 2 },
    { L"date", 8454, 6 }, { L"dateTime", 8455, 6 }, { L"time", 8486, 6 },
    { L"base64Binary", 8451, 1 }, { L"hexBinary", 8463, 1 }, { L"NMTOKEN", 8476, 1 },
    { L"NCName", 8474, 1 }, { L"Name", 8473, 1 }, { L"ID", 8464, 1 },
    { L"anyType", 8449, 0 }, { L"anySimpleType", 8703, 0 },
};

static const wchar_t* mxSxLocal(const wchar_t* qname) {
    if (!qname) return L"";
    const wchar_t* c = wcschr(qname, L':');
    return c ? c + 1 : qname;
}
static int mxSxNameIs(const wchar_t* qname, const wchar_t* local) {
    return mxEq(mxSxLocal(qname), local);
}
static int mxSxIsElem(MxNode* n, const wchar_t* local) {
    return n && n->ntype == MX_N_ELEMENT && mxSxNameIs(n->name, local);
}
static const wchar_t* mxSxAttr(MxNode* n, const wchar_t* name) {
    if (!n) return NULL;
    for (int i = 0; i < n->nattrs; i++) {
        MxNode* a = n->attrs[i];
        if (a && a->name && mxEq(a->name, name)) return a->value ? a->value : L"";
    }
    return NULL;
}
static MxNode* mxSxChild(MxNode* n, const wchar_t* local) {
    if (!n) return NULL;
    for (int i = 0; i < n->nkids; i++) {
        MxNode* k = n->kids[i];
        if (mxSxIsElem(k, local)) return k;
    }
    return NULL;
}
static const MxBuiltin* mxSxBuiltin(const wchar_t* qname) {
    if (!qname || !*qname) return NULL;
    const wchar_t* loc = mxSxLocal(qname);
    for (int i = 0; i < MX_ARRAY_COUNT(kMxBuiltins); i++)
        if (mxEq(kMxBuiltins[i].name, loc)) return &kMxBuiltins[i];
    return NULL;
}
static int mxSxNodeSom(MxNode* n) {
    if (!n || n->ntype != MX_N_ELEMENT) return 0;
    const wchar_t* l = mxSxLocal(n->name ? n->name : L"");
    if (mxEq(l, L"schema")) return MX_SOM_SCHEMA;
    if (mxEq(l, L"element")) return MX_SOM_ELEMENT;
    if (mxEq(l, L"attribute")) return MX_SOM_ATTRIBUTE;
    if (mxEq(l, L"attributeGroup")) return MX_SOM_ATTRIBUTEGROUP;
    if (mxEq(l, L"complexType")) return MX_SOM_COMPLEXTYPE;
    if (mxEq(l, L"simpleType")) return MX_SOM_SIMPLETYPE;
    if (mxEq(l, L"group")) return MX_SOM_GROUP;
    if (mxEq(l, L"notation")) return MX_SOM_NOTATION;
    if (mxEq(l, L"any")) return MX_SOM_ANY;
    if (mxEq(l, L"anyAttribute")) return MX_SOM_ANYATTRIBUTE;
    if (mxEq(l, L"sequence")) return MX_SOM_SEQUENCE;
    if (mxEq(l, L"choice")) return MX_SOM_CHOICE;
    if (mxEq(l, L"all")) return MX_SOM_ALL;
    if (mxEq(l, L"key")) return MX_SOM_KEY;
    if (mxEq(l, L"keyref")) return MX_SOM_KEYREF;
    if (mxEq(l, L"unique")) return MX_SOM_UNIQUE;
    return 0;
}
static MxNode* mxSxSchemaRoot(MxSchema* s, int idx) {
    if (!s || idx < 0 || idx >= s->count) return NULL;
    MxNode* n = s->entries[idx].node;
    if (!n) return NULL;
    if (n->ntype == MX_N_DOCUMENT) {
        for (int i = 0; i < n->nkids; i++)
            if (n->kids[i] && n->kids[i]->ntype == MX_N_ELEMENT) return n->kids[i];
        return NULL;
    }
    return n;
}
static MxNode* mxSxFindGlobal(MxSchema* s, const wchar_t* kindLocal, const wchar_t* name) {
    if (!s || !name || !*name) return NULL;
    for (int i = 0; i < s->count; i++) {
        MxNode* root = mxSxSchemaRoot(s, i);
        if (!root) continue;
        for (int k = 0; k < root->nkids; k++) {
            MxNode* c = root->kids[k];
            if (!mxSxIsElem(c, kindLocal)) continue;
            const wchar_t* nm = mxSxAttr(c, L"name");
            if (nm && mxEq(nm, name)) return c;
        }
    }
    return NULL;
}
static MxNode* mxSxFindTypeDecl(MxSchema* s, const wchar_t* typeName, int* isComplex) {
    const wchar_t* loc = mxSxLocal(typeName);
    MxNode* n = mxSxFindGlobal(s, L"complexType", loc);
    if (n) { if (isComplex) *isComplex = 1; return n; }
    n = mxSxFindGlobal(s, L"simpleType", loc);
    if (n) { if (isComplex) *isComplex = 0; return n; }
    return NULL;
}

static MxSchemaObj* mxSxObjNew(MxSchema* owner, MxNode* node, int somType, const wchar_t* nameOverride) {
    MxSchemaObj* o = (MxSchemaObj*)mxNewObj(MX_K_SCHEMAOBJ, sizeof(MxSchemaObj));
    if (!o) return NULL;
    if (owner) { mxAddRef((MxObj*)owner); o->owner = owner; }
    if (node) { mxAddRef((MxObj*)node); o->node = node; }
    o->somType = somType;
    if (nameOverride) o->name = mxDup(nameOverride);
    return o;
}
static MxSchemaColl* mxSxCollNew(MxObj* owner, int strMode) {
    MxSchemaColl* c = (MxSchemaColl*)mxNewObj(strMode ? MX_K_SCHEMASTRCOLL : MX_K_SCHEMAICOLL, sizeof(MxSchemaColl));
    if (!c) return NULL;
    if (owner) { mxAddRef(owner); c->owner = owner; }
    c->strMode = strMode;
    return c;
}
static void mxSxCollAddNode(MxSchemaColl* c, MxNode* n, int somType) {
    if (!c || !n) return;
    MxNode** nn = (MxNode**)realloc(c->nodes, (size_t)(c->count + 1) * sizeof(MxNode*));
    if (!nn) return;
    c->nodes = nn;
    int* nt = (int*)realloc(c->somTypes, (size_t)(c->count + 1) * sizeof(int));
    if (!nt) return;
    c->somTypes = nt;
    c->nodes[c->count] = n;
    c->somTypes[c->count] = somType;
    mxAddRef((MxObj*)n);
    c->count++;
}
static void mxSxCollAddStr(MxSchemaColl* c, const wchar_t* s) {
    if (!c) return;
    wchar_t** ns = (wchar_t**)realloc(c->strs, (size_t)(c->count + 1) * sizeof(wchar_t*));
    if (!ns) return;
    c->strs = ns;
    c->strs[c->count] = mxDup(s ? s : L"");
    c->count++;
}
static MxSchemaColl* mxSxChildrenColl(MxSchema* owner, MxNode* parent, const wchar_t* local, int somOverride) {
    MxSchemaColl* c = mxSxCollNew((MxObj*)owner, 0);
    if (!c || !parent) return c;
    for (int i = 0; i < parent->nkids; i++) {
        MxNode* k = parent->kids[i];
        if (!mxSxIsElem(k, local)) continue;
        mxSxCollAddNode(c, k, somOverride ? somOverride : mxSxNodeSom(k));
    }
    return c;
}
static MxSchemaObj* mxSxOwnerSchemaObj(MxSchemaObj* o) {
    if (!o || !o->owner) return NULL;
    MxNode* root = mxSxSchemaRoot(o->owner, 0);
    return mxSxObjNew(o->owner, root, MX_SOM_SCHEMA, NULL);
}
static MxSchemaObj* mxSxTypeObj(MxSchema* owner, MxNode* decl) {
    if (!owner || !decl) return NULL;
    MxNode* ct = mxSxChild(decl, L"complexType");
    if (ct) return mxSxObjNew(owner, ct, MX_SOM_COMPLEXTYPE, NULL);
    MxNode* st = mxSxChild(decl, L"simpleType");
    if (st) return mxSxObjNew(owner, st, MX_SOM_SIMPLETYPE, NULL);
    const wchar_t* tn = mxSxAttr(decl, L"type");
    if (!tn || !*tn) return NULL;
    const MxBuiltin* b = mxSxBuiltin(tn);
    if (b) return mxSxObjNew(owner, NULL, b->som, b->name);
    int isC = 0;
    MxNode* g = mxSxFindTypeDecl(owner, tn, &isC);
    if (g) return mxSxObjNew(owner, g, isC ? MX_SOM_COMPLEXTYPE : MX_SOM_SIMPLETYPE, NULL);
    return NULL;
}

static void mxSxFail(wchar_t* reason, int cap, const wchar_t* fmt, ...) {
    if (!reason || cap < 2) return;
    va_list ap;
    va_start(ap, fmt);
    _vsnwprintf(reason, cap - 1, fmt, ap);
    va_end(ap);
    reason[cap - 1] = 0;
}
static int mxSxIsIntText(const wchar_t* t) {
    if (!t) return 0;
    while (*t == L' ' || *t == L'\t' || *t == L'\r' || *t == L'\n') t++;
    if (*t == L'+' || *t == L'-') t++;
    if (!*t) return 0;
    int n = 0;
    while (*t >= L'0' && *t <= L'9') { t++; n++; }
    while (*t == L' ' || *t == L'\t' || *t == L'\r' || *t == L'\n') t++;
    return n > 0 && *t == 0;
}
static int mxSxIsDecText(const wchar_t* t) {
    if (!t) return 0;
    while (*t == L' ' || *t == L'\t' || *t == L'\r' || *t == L'\n') t++;
    if (*t == L'+' || *t == L'-') t++;
    int digits = 0, dot = 0;
    while (*t) {
        if (*t >= L'0' && *t <= L'9') { digits++; t++; }
        else if (*t == L'.' && !dot) { dot = 1; t++; }
        else break;
    }
    while (*t == L' ' || *t == L'\t' || *t == L'\r' || *t == L'\n') t++;
    return digits > 0 && *t == 0;
}
static int mxSxIsDateText(const wchar_t* t) {
    if (!t) return 0;
    if (wcslen(t) < 10) return 0;
    for (int i = 0; i < 10; i++) {
        if (i == 4 || i == 7) { if (t[i] != L'-') return 0; }
        else if (t[i] < L'0' || t[i] > L'9') return 0;
    }
    return 1;
}
static int mxSxValidateSimple(MxSchema* s, MxNode* typeNode, const wchar_t* typeName, const wchar_t* data,
                              wchar_t* reason, int cap, int depth) {
    if (depth > 8) return 1;
    const wchar_t* base = typeName;
    MxNode* restr = NULL;
    MxNode* tn = typeNode;
    if (tn && mxSxIsElem(tn, L"simpleType")) {
        restr = mxSxChild(tn, L"restriction");
        if (restr) base = mxSxAttr(restr, L"base");
        else {
            MxNode* list = mxSxChild(tn, L"list");
            if (list) base = mxSxAttr(list, L"itemType");
            else return 1;   // union / empty simpleType: skip
        }
    } else if (tn && mxSxIsElem(tn, L"complexType")) {
        MxNode* sc = mxSxChild(tn, L"simpleContent");
        if (!sc) return 1;
        MxNode* ext = mxSxChild(sc, L"extension");
        MxNode* res = mxSxChild(sc, L"restriction");
        if (ext) base = mxSxAttr(ext, L"base");
        else if (res) { base = mxSxAttr(res, L"base"); restr = res; }
    }
    const wchar_t* baseLoc = base ? mxSxLocal(base) : NULL;
    const MxBuiltin* b = baseLoc ? mxSxBuiltin(baseLoc) : NULL;
    if (!b && base && *base) {
        int isC = 0;
        MxNode* g = mxSxFindTypeDecl(s, base, &isC);
        if (g && !isC) {
            if (!mxSxValidateSimple(s, g, NULL, data, reason, cap, depth + 1)) return 0;
        }
    } else if (b) {
        int ok = 1;
        if (b->vt == 2) ok = mxSxIsIntText(data);
        else if (b->vt == 3 || b->vt == 5) ok = mxSxIsDecText(data);
        else if (b->vt == 4) ok = (data && (_wcsicmp(data, L"true") == 0 || _wcsicmp(data, L"false") == 0
                                            || wcscmp(data, L"1") == 0 || wcscmp(data, L"0") == 0));
        else if (b->vt == 6) ok = mxSxIsDateText(data);
        if (!ok) {
            mxSxFail(reason, cap, L"value '%ls' is not valid for type '%ls'", data ? data : L"", b->name);
            return 0;
        }
    }
    if (restr) {
        int len = data ? (int)wcslen(data) : 0;
        int hasEnum = 0, enumHit = 0;
        for (int i = 0; i < restr->nkids; i++) {
            MxNode* f = restr->kids[i];
            if (!f || f->ntype != MX_N_ELEMENT) continue;
            const wchar_t* fl = mxSxLocal(f->name ? f->name : L"");
            const wchar_t* val = mxSxAttr(f, L"value");
            if (!val) continue;
            if (mxEq(fl, L"enumeration")) {
                hasEnum = 1;
                if (data && wcscmp(val, data) == 0) enumHit = 1;
            } else if (mxEq(fl, L"length")) {
                if (len != wcstol(val, NULL, 10)) {
                    mxSxFail(reason, cap, L"length of '%ls' must be %ls", data ? data : L"", val);
                    return 0;
                }
            } else if (mxEq(fl, L"minLength")) {
                if (len < wcstol(val, NULL, 10)) {
                    mxSxFail(reason, cap, L"length of '%ls' is less than %ls", data ? data : L"", val);
                    return 0;
                }
            } else if (mxEq(fl, L"maxLength")) {
                if (len > wcstol(val, NULL, 10)) {
                    mxSxFail(reason, cap, L"length of '%ls' exceeds %ls", data ? data : L"", val);
                    return 0;
                }
            } else if (mxEq(fl, L"minInclusive") || mxEq(fl, L"maxInclusive")
                       || mxEq(fl, L"minExclusive") || mxEq(fl, L"maxExclusive")) {
                double dv = data ? wcstod(data, NULL) : 0.0;
                double fv = wcstod(val, NULL);
                if (mxEq(fl, L"minInclusive") && dv < fv) { mxSxFail(reason, cap, L"value '%ls' is less than minInclusive %ls", data ? data : L"", val); return 0; }
                if (mxEq(fl, L"maxInclusive") && dv > fv) { mxSxFail(reason, cap, L"value '%ls' exceeds maxInclusive %ls", data ? data : L"", val); return 0; }
                if (mxEq(fl, L"minExclusive") && dv <= fv) { mxSxFail(reason, cap, L"value '%ls' must be greater than %ls", data ? data : L"", val); return 0; }
                if (mxEq(fl, L"maxExclusive") && dv >= fv) { mxSxFail(reason, cap, L"value '%ls' must be less than %ls", data ? data : L"", val); return 0; }
            }
        }
        if (hasEnum && !enumHit) {
            mxSxFail(reason, cap, L"value '%ls' is not in enumeration", data ? data : L"");
            return 0;
        }
    }
    return 1;
}
static int mxSxTypeIsValid(MxSchema* s, MxNode* typeNode, MxSchemaObj* obj, const wchar_t* data) {
    wchar_t reason[256];
    reason[0] = 0;
    if (obj && obj->name) return mxSxValidateSimple(s, NULL, obj->name, data, reason, 256, 0);
    if (typeNode) return mxSxValidateSimple(s, typeNode, NULL, data, reason, 256, 0);
    return 1;
}

static int mxSxCheckSchemaDoc(MxSchema* s, MxNode* root, wchar_t* reason, int cap) {
    if (!root || root->ntype != MX_N_ELEMENT || !mxSxIsElem(root, L"schema")) {
        mxSxFail(reason, cap, L"Root element must be 'schema'");
        return 0;
    }
    for (int i = 0; i < root->nkids; i++) {
        MxNode* k = root->kids[i];
        if (!k || k->ntype != MX_N_ELEMENT) continue;
        if (mxSxIsElem(k, L"element")) {
            const wchar_t* nm = mxSxAttr(k, L"name");
            const wchar_t* rf = mxSxAttr(k, L"ref");
            if ((!nm || !*nm) && (!rf || !*rf)) { mxSxFail(reason, cap, L"element declaration requires name or ref"); return 0; }
            const wchar_t* tn = mxSxAttr(k, L"type");
            if (tn && *tn && !mxSxBuiltin(tn)) {
                int isC = 0;
                if (!mxSxFindTypeDecl(s, tn, &isC)) {
                    mxSxFail(reason, cap, L"undefined type '%ls' for element '%ls'", tn, nm ? nm : L"?");
                    return 0;
                }
            }
            const wchar_t* mn = mxSxAttr(k, L"minOccurs");
            const wchar_t* mx = mxSxAttr(k, L"maxOccurs");
            if (mn && *mn && wcstol(mn, NULL, 10) < 0) { mxSxFail(reason, cap, L"invalid minOccurs '%ls'", mn); return 0; }
            if (mx && *mx && _wcsicmp(mx, L"unbounded") != 0 && wcstol(mx, NULL, 10) < 0) { mxSxFail(reason, cap, L"invalid maxOccurs '%ls'", mx); return 0; }
        } else if (mxSxIsElem(k, L"attribute")) {
            const wchar_t* nm = mxSxAttr(k, L"name");
            const wchar_t* rf = mxSxAttr(k, L"ref");
            if ((!nm || !*nm) && (!rf || !*rf)) { mxSxFail(reason, cap, L"attribute declaration requires name or ref"); return 0; }
            const wchar_t* tn = mxSxAttr(k, L"type");
            if (tn && *tn && !mxSxBuiltin(tn)) {
                int isC = 0;
                if (!mxSxFindTypeDecl(s, tn, &isC)) {
                    mxSxFail(reason, cap, L"undefined type '%ls' for attribute '%ls'", tn, nm ? nm : L"?");
                    return 0;
                }
            }
        } else if (mxSxIsElem(k, L"complexType") || mxSxIsElem(k, L"simpleType")) {
            const wchar_t* nm = mxSxAttr(k, L"name");
            if (!nm || !*nm) { mxSxFail(reason, cap, L"global type requires a name"); return 0; }
            if (mxSxIsElem(k, L"simpleType")) {
                MxNode* r = mxSxChild(k, L"restriction");
                if (r) {
                    const wchar_t* base = mxSxAttr(r, L"base");
                    if (base && *base && !mxSxBuiltin(base)) {
                        int isC = 0;
                        if (!mxSxFindTypeDecl(s, base, &isC)) { mxSxFail(reason, cap, L"undefined base type '%ls'", base); return 0; }
                    }
                }
            }
        }
    }
    return 1;
}

static MxNode* mxSxResolveElementDecl(MxSchema* s, MxNode* decl) {
    if (!decl) return NULL;
    const wchar_t* ref = mxSxAttr(decl, L"ref");
    if (ref && *ref) {
        MxNode* g = mxSxFindGlobal(s, L"element", mxSxLocal(ref));
        if (g) return g;
    }
    return decl;
}
static const wchar_t* mxSxDeclName(MxNode* decl) {
    if (!decl) return NULL;
    const wchar_t* nm = mxSxAttr(decl, L"name");
    if (nm && *nm) return mxSxLocal(nm);
    const wchar_t* ref = mxSxAttr(decl, L"ref");
    if (ref && *ref) return mxSxLocal(ref);
    return NULL;
}
static int mxSxOccurs(MxNode* decl, int isMax) {
    const wchar_t* v = mxSxAttr(decl, isMax ? L"maxOccurs" : L"minOccurs");
    if (!v || !*v) return 1;
    if (isMax && _wcsicmp(v, L"unbounded") == 0) return 1000000;
    int n = (int)wcstol(v, NULL, 10);
    return n < 0 ? 0 : n;
}
static int mxSxValidateElement(MxSchema* s, MxNode* el, MxNode* decl, wchar_t* reason, int cap, int depth);

static int mxSxValidateContentModel(MxSchema* s, MxNode* el, MxNode* model, wchar_t* reason, int cap, int depth) {
    int kidCount = 0;
    for (int i = 0; i < el->nkids; i++)
        if (el->kids[i] && el->kids[i]->ntype == MX_N_ELEMENT) kidCount++;
    int isSeq = mxSxIsElem(model, L"sequence");
    int isChoice = mxSxIsElem(model, L"choice");
    int isAll = mxSxIsElem(model, L"all");
    MxNode* decls[256];
    int nd = 0;
    for (int i = 0; i < model->nkids && nd < 256; i++) {
        MxNode* k = model->kids[i];
        if (mxSxIsElem(k, L"element") || mxSxIsElem(k, L"any")) decls[nd++] = k;
    }
    if (isSeq) {
        int ki = 0;
        for (int di = 0; di < nd; di++) {
            MxNode* d = decls[di];
            int mn = mxSxOccurs(d, 0);
            int mx = mxSxOccurs(d, 1);
            int cnt = 0;
            if (mxSxIsElem(d, L"any")) {
                while (ki < el->nkids && cnt < mx) {
                    MxNode* kid = el->kids[ki];
                    ki++;
                    if (kid && kid->ntype == MX_N_ELEMENT) cnt++;
                }
            } else {
                const wchar_t* dn = mxSxDeclName(d);
                while (cnt < mx) {
                    while (ki < el->nkids && (!el->kids[ki] || el->kids[ki]->ntype != MX_N_ELEMENT)) ki++;
                    if (ki >= el->nkids) break;
                    MxNode* kid = el->kids[ki];
                    if (!dn || !mxEq(mxSxLocal(kid->name ? kid->name : L""), dn)) break;
                    if (!mxSxValidateElement(s, kid, mxSxResolveElementDecl(s, d), reason, cap, depth + 1)) return 0;
                    ki++;
                    cnt++;
                }
            }
            if (cnt < mn) {
                mxSxFail(reason, cap, L"missing required element '%ls'", mxSxDeclName(d) ? mxSxDeclName(d) : L"?");
                return 0;
            }
        }
        while (ki < el->nkids && (!el->kids[ki] || el->kids[ki]->ntype != MX_N_ELEMENT)) ki++;
        if (ki < el->nkids) {
            MxNode* kid = el->kids[ki];
            mxSxFail(reason, cap, L"unexpected element '%ls'", mxSxLocal(kid->name ? kid->name : L""));
            return 0;
        }
        return 1;
    }
    if (isChoice) {
        int mn = mxSxOccurs(model, 0);
        int mx = mxSxOccurs(model, 1);
        if (kidCount < mn || kidCount > mx) {
            mxSxFail(reason, cap, L"choice particle count %d out of range", kidCount);
            return 0;
        }
        for (int i = 0; i < el->nkids; i++) {
            MxNode* kid = el->kids[i];
            if (!kid || kid->ntype != MX_N_ELEMENT) continue;
            int matched = 0;
            for (int di = 0; di < nd; di++) {
                MxNode* d = decls[di];
                if (mxSxIsElem(d, L"any")) { matched = 1; break; }
                const wchar_t* dn = mxSxDeclName(d);
                if (dn && mxEq(mxSxLocal(kid->name ? kid->name : L""), dn)) {
                    if (!mxSxValidateElement(s, kid, mxSxResolveElementDecl(s, d), reason, cap, depth + 1)) return 0;
                    matched = 1;
                    break;
                }
            }
            if (!matched) {
                mxSxFail(reason, cap, L"element '%ls' not allowed in choice", mxSxLocal(kid->name ? kid->name : L""));
                return 0;
            }
        }
        return 1;
    }
    if (isAll) {
        int seen[256];
        memset(seen, 0, sizeof(seen));
        for (int i = 0; i < el->nkids; i++) {
            MxNode* kid = el->kids[i];
            if (!kid || kid->ntype != MX_N_ELEMENT) continue;
            int matched = 0;
            for (int di = 0; di < nd; di++) {
                const wchar_t* dn = mxSxDeclName(decls[di]);
                if (dn && mxEq(mxSxLocal(kid->name ? kid->name : L""), dn)) {
                    if (seen[di]) { mxSxFail(reason, cap, L"element '%ls' occurs more than once", dn); return 0; }
                    seen[di] = 1;
                    if (!mxSxValidateElement(s, kid, mxSxResolveElementDecl(s, decls[di]), reason, cap, depth + 1)) return 0;
                    matched = 1;
                    break;
                }
            }
            if (!matched) {
                mxSxFail(reason, cap, L"element '%ls' not allowed in all", mxSxLocal(kid->name ? kid->name : L""));
                return 0;
            }
        }
        for (int di = 0; di < nd; di++) {
            int mn = mxSxOccurs(decls[di], 0);
            if (mn > 0 && !seen[di]) {
                mxSxFail(reason, cap, L"missing required element '%ls'", mxSxDeclName(decls[di]) ? mxSxDeclName(decls[di]) : L"?");
                return 0;
            }
        }
        return 1;
    }
    return 1;
}

static int mxSxValidateElement(MxSchema* s, MxNode* el, MxNode* decl, wchar_t* reason, int cap, int depth) {
    if (depth > 32) return 1;
    decl = mxSxResolveElementDecl(s, decl);
    if (!decl) return 1;
    MxNode* inlineCT = mxSxChild(decl, L"complexType");
    MxNode* inlineST = mxSxChild(decl, L"simpleType");
    const wchar_t* typeName = mxSxAttr(decl, L"type");
    MxNode* ctNode = NULL;
    MxNode* stNode = NULL;
    if (inlineCT) ctNode = inlineCT;
    else if (inlineST) stNode = inlineST;
    else if (typeName && *typeName) {
        const MxBuiltin* b = mxSxBuiltin(typeName);
        if (b) {
            if (b->vt == 0) return 1;
            for (int i = 0; i < el->nkids; i++)
                if (el->kids[i] && el->kids[i]->ntype == MX_N_ELEMENT) {
                    mxSxFail(reason, cap, L"element '%ls' of simple type '%ls' has child elements",
                             mxSxLocal(el->name ? el->name : L""), b->name);
                    return 0;
                }
            wchar_t* text = mxNodeTextAlloc(el);
            int ok = mxSxValidateSimple(s, NULL, b->name, text ? text : L"", reason, cap, 0);
            free(text);
            return ok;
        }
        int isC = 0;
        MxNode* g = mxSxFindTypeDecl(s, typeName, &isC);
        if (g) { if (isC) ctNode = g; else stNode = g; }
        else return 1;
    } else {
        return 1;
    }
    if (stNode) {
        for (int i = 0; i < el->nkids; i++)
            if (el->kids[i] && el->kids[i]->ntype == MX_N_ELEMENT) {
                mxSxFail(reason, cap, L"element '%ls' of simple type has child elements",
                         mxSxLocal(el->name ? el->name : L""));
                return 0;
            }
        wchar_t* text = mxNodeTextAlloc(el);
        int ok = mxSxValidateSimple(s, stNode, NULL, text ? text : L"", reason, cap, 0);
        free(text);
        return ok;
    }
    if (ctNode) {
        MxNode* sc = mxSxChild(ctNode, L"simpleContent");
        if (sc) {
            MxNode* ext = mxSxChild(sc, L"extension");
            MxNode* res = mxSxChild(sc, L"restriction");
            const wchar_t* base = ext ? mxSxAttr(ext, L"base") : (res ? mxSxAttr(res, L"base") : NULL);
            if (base && *base) {
                const MxBuiltin* b = mxSxBuiltin(base);
                if (b && b->vt != 0) {
                    wchar_t* text = mxNodeTextAlloc(el);
                    int ok = mxSxValidateSimple(s, NULL, b->name, text ? text : L"", reason, cap, 0);
                    free(text);
                    if (!ok) return 0;
                } else if (!b) {
                    int isC = 0;
                    MxNode* g = mxSxFindTypeDecl(s, base, &isC);
                    if (g && !isC) {
                        wchar_t* text = mxNodeTextAlloc(el);
                        int ok = mxSxValidateSimple(s, g, NULL, text ? text : L"", reason, cap, 0);
                        free(text);
                        if (!ok) return 0;
                    }
                }
            }
        }
        int hasAnyAttr = mxSxChild(ctNode, L"anyAttribute") != NULL;
        MxNode* attrs[128];
        int na = 0;
        for (int i = 0; i < ctNode->nkids && na < 128; i++) {
            MxNode* k = ctNode->kids[i];
            if (mxSxIsElem(k, L"attribute")) attrs[na++] = k;
            else if (mxSxIsElem(k, L"complexContent") || mxSxIsElem(k, L"simpleContent")) {
                MxNode* ext = mxSxChild(k, L"extension");
                MxNode* res = mxSxChild(k, L"restriction");
                MxNode* h = ext ? ext : res;
                if (h) for (int j = 0; j < h->nkids && na < 128; j++)
                    if (mxSxIsElem(h->kids[j], L"attribute")) attrs[na++] = h->kids[j];
            }
        }
        for (int ai = 0; ai < na; ai++) {
            MxNode* ad = attrs[ai];
            const wchar_t* use = mxSxAttr(ad, L"use");
            int required = use && _wcsicmp(use, L"required") == 0;
            const wchar_t* nm = mxSxAttr(ad, L"name");
            if (!nm || !*nm) {
                const wchar_t* rf = mxSxAttr(ad, L"ref");
                nm = rf ? mxSxLocal(rf) : NULL;
            }
            if (!nm) continue;
            MxNode* av = mxAttrFind(el, nm);
            if (!av) {
                if (required) { mxSxFail(reason, cap, L"required attribute '%ls' is missing", nm); return 0; }
                continue;
            }
            const wchar_t* at = mxSxAttr(ad, L"type");
            if (at && *at) {
                const MxBuiltin* b = mxSxBuiltin(at);
                if (b && b->vt != 0) {
                    if (!mxSxValidateSimple(s, NULL, b->name, av->value ? av->value : L"", reason, cap, 0)) return 0;
                } else if (!b) {
                    int isC = 0;
                    MxNode* g = mxSxFindTypeDecl(s, at, &isC);
                    if (g && !isC && !mxSxValidateSimple(s, g, NULL, av->value ? av->value : L"", reason, cap, 0)) return 0;
                }
            }
        }
        if (!hasAnyAttr) {
            for (int ai = 0; ai < el->nattrs; ai++) {
                MxNode* a = el->attrs[ai];
                if (!a || !a->name) continue;
                if (_wcsnicmp(a->name, L"xmlns", 5) == 0) continue;
                if (a->name[0] == L'x' && a->name[1] == L's' && a->name[2] == L'i' && a->name[3] == L':') continue;
                int found = 0;
                for (int k = 0; k < na; k++) {
                    const wchar_t* nm = mxSxAttr(attrs[k], L"name");
                    if (!nm || !*nm) {
                        const wchar_t* rf = mxSxAttr(attrs[k], L"ref");
                        nm = rf ? mxSxLocal(rf) : NULL;
                    }
                    if (nm && mxEq(nm, a->name)) { found = 1; break; }
                }
                if (!found) { mxSxFail(reason, cap, L"attribute '%ls' is not allowed", a->name); return 0; }
            }
        }
        MxNode* model = mxSxChild(ctNode, L"sequence");
        if (!model) model = mxSxChild(ctNode, L"choice");
        if (!model) model = mxSxChild(ctNode, L"all");
        if (!model) {
            MxNode* cc = mxSxChild(ctNode, L"complexContent");
            if (cc) {
                MxNode* ext = mxSxChild(cc, L"extension");
                MxNode* res = mxSxChild(cc, L"restriction");
                MxNode* h = ext ? ext : res;
                if (h) {
                    model = mxSxChild(h, L"sequence");
                    if (!model) model = mxSxChild(h, L"choice");
                    if (!model) model = mxSxChild(h, L"all");
                }
            }
        }
        if (model) {
            if (!mxSxValidateContentModel(s, el, model, reason, cap, depth)) return 0;
        } else {
            for (int i = 0; i < el->nkids; i++)
                if (el->kids[i] && el->kids[i]->ntype == MX_N_ELEMENT) {
                    mxSxFail(reason, cap, L"element '%ls' is not allowed",
                             mxSxLocal(el->kids[i]->name ? el->kids[i]->name : L""));
                    return 0;
                }
        }
    }
    return 1;
}

static int mxDocValidateSchema(MxDoc* d) {
    if (!d || !d->schemas) return 1;
    if (((MxObj*)d->schemas)->kind != MX_K_SCHEMA) return 1;
    MxSchema* s = (MxSchema*)d->schemas;
    if (s->count == 0) return 1;
    MxNode* root = NULL;
    for (int i = 0; i < ((MxNode*)d)->nkids; i++)
        if (((MxNode*)d)->kids[i] && ((MxNode*)d)->kids[i]->ntype == MX_N_ELEMENT) { root = ((MxNode*)d)->kids[i]; break; }
    wchar_t reason[256];
    reason[0] = 0;
    if (!root) {
        mxSxFail(reason, 256, L"document has no root element");
    } else {
        const wchar_t* rn = mxSxLocal(root->name ? root->name : L"");
        MxNode* decl = mxSxFindGlobal(s, L"element", rn);
        if (!decl) mxSxFail(reason, 256, L"No matching global declaration for element '%ls'", rn);
        else if (!mxSxValidateElement(s, root, decl, reason, 256, 0)) { /* reason set */ }
    }
    if (reason[0]) {
        mxDocSetParseError(d, (int)0xC00CE508, reason, d->url ? d->url : L"", L"", 0, 0, 0);
        return 0;
    }
    mxDocSetParseError(d, 0, L"", d->url ? d->url : L"", L"", 0, 0, 0);
    return 1;
}

static int mxDocValidateNode(MxDoc* d, MxNode* node) {
    if (!d || !node) return 0;
    if (node->ntype == MX_N_DOCUMENT) return mxDocValidateSchema(d);
    MxSchema* s = (d->schemas && ((MxObj*)d->schemas)->kind == MX_K_SCHEMA) ? (MxSchema*)d->schemas : NULL;
    wchar_t reason[256];
    reason[0] = 0;
    if (!s || s->count == 0) {
        mxDocSetParseError(d, 0, L"", d->url ? d->url : L"", L"", 0, 0, 0);
        return 1;
    }
    const wchar_t* rn = mxSxLocal(node->name ? node->name : L"");
    MxNode* decl = mxSxFindGlobal(s, L"element", rn);
    if (!decl) mxSxFail(reason, 256, L"No matching global declaration for element '%ls'", rn);
    else if (!mxSxValidateElement(s, node, decl, reason, 256, 0)) { /* reason set */ }
    if (reason[0]) {
        mxDocSetParseError(d, (int)0xC00CE508, reason, d->url ? d->url : L"", L"", 0, 0, 0);
        return 0;
    }
    mxDocSetParseError(d, 0, L"", d->url ? d->url : L"", L"", 0, 0, 0);
    return 1;
}

static HRESULT mxInvokeSchemaObj(MxSchemaObj* o, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    (void)flags;
    MxNode* n = o->node;
    MxSchema* s = o->owner;
    MxNode* root = mxSxSchemaRoot(s, 0);
    switch (dispid) {
    case 1457: { // name
        if (o->name) { mxSetBstr(result, o->name); return S_OK; }
        if (o->somType == MX_SOM_SCHEMA) { mxSetBstr(result, L""); return S_OK; }
        const wchar_t* nm = n ? mxSxAttr(n, L"name") : NULL;
        if (!nm || !*nm) {
            const wchar_t* rf = n ? mxSxAttr(n, L"ref") : NULL;
            nm = rf ? mxSxLocal(rf) : L"";
        }
        mxSetBstr(result, nm ? nm : L"");
        return S_OK;
    }
    case 1459: { // namespaceURI
        const wchar_t* tns = root ? mxSxAttr(root, L"targetNamespace") : NULL;
        mxSetBstr(result, tns ? tns : L"");
        return S_OK;
    }
    case 1467: { // schema
        mxSetObjTake(result, (MxObj*)mxSxOwnerSchemaObj(o));
        return S_OK;
    }
    case 1440: {
        const wchar_t* id = n ? mxSxAttr(n, L"id") : NULL;
        mxSetBstr(result, id ? id : L"");
        return S_OK;
    }
    case 1446: mxSetInt(result, o->somType); return S_OK;
    case 1478: mxSetObj(result, NULL); return S_OK;
    case 1483: mxSetBool(result, 0); return S_OK;
    case 1474: {
        const wchar_t* t = n ? mxSxAttr(n, L"targetNamespace") : NULL;
        mxSetBstr(result, t ? t : L"");
        return S_OK;
    }
    case 1481: {
        const wchar_t* v = n ? mxSxAttr(n, L"version") : NULL;
        mxSetBstr(result, v ? v : L"");
        return S_OK;
    }
    case 1434: mxSetObjTake(result, (MxObj*)mxSxChildrenColl(s, n, L"element", MX_SOM_ELEMENT)); return S_OK;
    case 1427: {
        MxSchemaColl* c = mxSxCollNew((MxObj*)s, 0);
        if (c && n) {
            for (int i = 0; i < n->nkids; i++) {
                MxNode* k = n->kids[i];
                if (mxSxIsElem(k, L"attribute")) mxSxCollAddNode(c, k, MX_SOM_ATTRIBUTE);
            }
        }
        mxSetObjTake(result, (MxObj*)c);
        return S_OK;
    }
    case 1477: {
        MxSchemaColl* c = mxSxCollNew((MxObj*)s, 0);
        if (c && n) {
            for (int i = 0; i < n->nkids; i++) {
                MxNode* k = n->kids[i];
                if (mxSxIsElem(k, L"complexType")) mxSxCollAddNode(c, k, MX_SOM_COMPLEXTYPE);
                else if (mxSxIsElem(k, L"simpleType")) mxSxCollAddNode(c, k, MX_SOM_SIMPLETYPE);
            }
        }
        mxSetObjTake(result, (MxObj*)c);
        return S_OK;
    }
    case 1426: mxSetObjTake(result, (MxObj*)mxSxChildrenColl(s, n, L"attributeGroup", MX_SOM_ATTRIBUTEGROUP)); return S_OK;
    case 1456: mxSetObjTake(result, (MxObj*)mxSxChildrenColl(s, n, L"group", MX_SOM_GROUP)); return S_OK;
    case 1460: mxSetObjTake(result, (MxObj*)mxSxChildrenColl(s, n, L"notation", MX_SOM_NOTATION)); return S_OK;
    case 1468: {
        MxSchemaColl* c = mxSxCollNew((MxObj*)s, 1);
        if (c && n) {
            for (int i = 0; i < n->nkids; i++) {
                MxNode* k = n->kids[i];
                if (mxSxIsElem(k, L"include") || mxSxIsElem(k, L"import") || mxSxIsElem(k, L"redefine")) {
                    const wchar_t* sl = mxSxAttr(k, L"schemaLocation");
                    if (sl) mxSxCollAddStr(c, sl);
                }
            }
        }
        mxSetObjTake(result, (MxObj*)c);
        return S_OK;
    }
    case 1455: {
        const wchar_t* v = n ? mxSxAttr(n, L"minOccurs") : NULL;
        mxSetInt(result, v && *v ? (int)wcstol(v, NULL, 10) : 1);
        return S_OK;
    }
    case 1451: {
        const wchar_t* v = n ? mxSxAttr(n, L"maxOccurs") : NULL;
        if (v && _wcsicmp(v, L"unbounded") == 0) mxSetBstr(result, L"unbounded");
        else mxSetInt(result, v && *v ? (int)wcstol(v, NULL, 10) : 1);
        return S_OK;
    }
    case 1476: mxSetObjTake(result, (MxObj*)mxSxTypeObj(s, n)); return S_OK;
    case 1469: mxSetObj(result, NULL); return S_OK;
    case 1431: {
        const wchar_t* v = n ? mxSxAttr(n, L"default") : NULL;
        mxSetBstr(result, v ? v : L"");
        return S_OK;
    }
    case 1438: {
        const wchar_t* v = n ? mxSxAttr(n, L"fixed") : NULL;
        mxSetBstr(result, v ? v : L"");
        return S_OK;
    }
    case 1443: {
        const wchar_t* v = n ? mxSxAttr(n, L"nillable") : NULL;
        mxSetBool(result, v && _wcsicmp(v, L"true") == 0 ? -1 : 0);
        return S_OK;
    }
    case 1444: {
        const wchar_t* v = n ? mxSxAttr(n, L"ref") : NULL;
        mxSetBool(result, v && *v ? -1 : 0);
        return S_OK;
    }
    case 1479: {
        const wchar_t* v = n ? mxSxAttr(n, L"use") : NULL;
        int u = 0;
        if (v && _wcsicmp(v, L"required") == 0) u = 2;
        else if (v && _wcsicmp(v, L"prohibited") == 0) u = 1;
        mxSetInt(result, u);
        return S_OK;
    }
    case 1441: {
        MxSchemaColl* c = mxSxCollNew((MxObj*)s, 0);
        if (c && n) {
            for (int i = 0; i < n->nkids; i++) {
                MxNode* k = n->kids[i];
                if (mxSxIsElem(k, L"key")) mxSxCollAddNode(c, k, MX_SOM_KEY);
                else if (mxSxIsElem(k, L"keyref")) mxSxCollAddNode(c, k, MX_SOM_KEYREF);
                else if (mxSxIsElem(k, L"unique")) mxSxCollAddNode(c, k, MX_SOM_UNIQUE);
            }
        }
        mxSetObjTake(result, (MxObj*)c);
        return S_OK;
    }
    case 1471: mxSetObj(result, NULL); return S_OK;
    case 1472: case 1433: case 1437: case 1464: mxSetInt(result, 0); return S_OK;
    case 1428: {
        MxSchemaColl* c = mxSxCollNew((MxObj*)s, 0);
        if (c && n) {
            const wchar_t* base = NULL;
            MxNode* restr = mxSxChild(n, L"restriction");
            if (restr) base = mxSxAttr(restr, L"base");
            MxNode* ext = mxSxChild(n, L"extension");
            if (ext) base = mxSxAttr(ext, L"base");
            MxNode* sc = mxSxChild(n, L"simpleContent");
            if (sc) {
                MxNode* e2 = mxSxChild(sc, L"extension");
                MxNode* r2 = mxSxChild(sc, L"restriction");
                if (e2) base = mxSxAttr(e2, L"base");
                if (r2) base = mxSxAttr(r2, L"base");
            }
            if (base && *base && !mxSxBuiltin(base)) {
                int isC = 0;
                MxNode* g = mxSxFindTypeDecl(s, base, &isC);
                if (g) mxSxCollAddNode(c, g, isC ? MX_SOM_COMPLEXTYPE : MX_SOM_SIMPLETYPE);
            }
        }
        mxSetObjTake(result, (MxObj*)c);
        return S_OK;
    }
    case 1480: {
        int v = -1;
        if (o->somType == MX_SOM_SIMPLETYPE) v = 0;
        mxSetInt(result, v);
        return S_OK;
    }
    case 1432: {
        int d = 0;
        if (n && mxSxChild(n, L"restriction")) d = 4;
        else if (n && mxSxChild(n, L"extension")) d = 2;
        mxSetInt(result, d);
        return S_OK;
    }
    case 1452: case 1453: case 1448: case 1449: {
        const wchar_t* want = (dispid == 1452) ? L"minExclusive" : (dispid == 1453) ? L"minInclusive"
                            : (dispid == 1448) ? L"maxExclusive" : L"maxInclusive";
        const wchar_t* val = NULL;
        if (n) {
            MxNode* f = mxSxChild(n, want);
            if (!f) { MxNode* r = mxSxChild(n, L"restriction"); if (r) f = mxSxChild(r, want); }
            if (f) val = mxSxAttr(f, L"value");
        }
        if (val) mxSetBstr(result, val); else mxSetNull(result);
        return S_OK;
    }
    case 1475: case 1439: case 1447: case 1454: case 1450: {
        const wchar_t* want = (dispid == 1475) ? L"totalDigits" : (dispid == 1439) ? L"fractionDigits"
                            : (dispid == 1447) ? L"length" : (dispid == 1454) ? L"minLength" : L"maxLength";
        const wchar_t* val = NULL;
        if (n) {
            MxNode* f = mxSxChild(n, want);
            if (!f) { MxNode* r = mxSxChild(n, L"restriction"); if (r) f = mxSxChild(r, want); }
            if (f) val = mxSxAttr(f, L"value");
        }
        if (val) mxSetInt(result, (int)wcstol(val, NULL, 10)); else mxSetNull(result);
        return S_OK;
    }
    case 1435: case 1462: {
        MxSchemaColl* c = mxSxCollNew((MxObj*)s, 1);
        const wchar_t* want = (dispid == 1435) ? L"enumeration" : L"pattern";
        if (c && n) {
            MxNode* holder = n;
            MxNode* r = mxSxChild(n, L"restriction");
            if (r) holder = r;
            for (int i = 0; i < holder->nkids; i++) {
                MxNode* k = holder->kids[i];
                if (!mxSxIsElem(k, want)) continue;
                const wchar_t* val = mxSxAttr(k, L"value");
                if (val) mxSxCollAddStr(c, val);
            }
        }
        mxSetObjTake(result, (MxObj*)c);
        return S_OK;
    }
    case 1482: {
        const wchar_t* val = NULL;
        if (n) {
            MxNode* f = mxSxChild(n, L"whitespace");
            if (!f) { MxNode* r = mxSxChild(n, L"restriction"); if (r) f = mxSxChild(r, L"whitespace"); }
            if (f) val = mxSxAttr(f, L"value");
        }
        int w = -1;
        if (val) {
            if (_wcsicmp(val, L"preserve") == 0) w = 0;
            else if (_wcsicmp(val, L"replace") == 0) w = 1;
            else if (_wcsicmp(val, L"collapse") == 0) w = 2;
        }
        mxSetInt(result, w);
        return S_OK;
    }
    case 1442: {
        const wchar_t* v = n ? mxSxAttr(n, L"abstract") : NULL;
        mxSetBool(result, v && _wcsicmp(v, L"true") == 0 ? -1 : 0);
        return S_OK;
    }
    case 1425: {
        MxNode* aa = n ? mxSxChild(n, L"anyAttribute") : NULL;
        mxSetObjTake(result, aa ? (MxObj*)mxSxObjNew(s, aa, MX_SOM_ANYATTRIBUTE, NULL) : NULL);
        return S_OK;
    }
    case 1430: {
        int ct = 0;
        if (o->somType == MX_SOM_COMPLEXTYPE && n) {
            if (mxSxChild(n, L"simpleContent")) ct = 1;
            else if (mxSxChild(n, L"sequence") || mxSxChild(n, L"choice") || mxSxChild(n, L"all")) ct = 2;
            else if (n->nkids > 0) ct = 2;
        }
        mxSetInt(result, ct);
        return S_OK;
    }
    case 1429: {
        MxNode* mg = NULL;
        if (n) {
            mg = mxSxChild(n, L"sequence");
            if (!mg) mg = mxSxChild(n, L"choice");
            if (!mg) mg = mxSxChild(n, L"all");
        }
        mxSetObjTake(result, mg ? (MxObj*)mxSxObjNew(s, mg, mxSxNodeSom(mg), NULL) : NULL);
        return S_OK;
    }
    case 1458: {
        MxSchemaColl* c = mxSxCollNew((MxObj*)s, 1);
        if (c && n) {
            const wchar_t* ns = mxSxAttr(n, L"namespace");
            if (ns && *ns) {
                const wchar_t* p = ns;
                while (*p) {
                    const wchar_t* sp = p;
                    while (*sp && *sp != L' ') sp++;
                    if (sp > p) {
                        wchar_t* t = mxDupN(p, (int)(sp - p));
                        mxSxCollAddStr(c, t);
                        free(t);
                    }
                    p = (*sp) ? sp + 1 : sp;
                }
            }
        }
        mxSetObjTake(result, (MxObj*)c);
        return S_OK;
    }
    case 1463: {
        const wchar_t* v = n ? mxSxAttr(n, L"processContents") : NULL;
        int pc = 3;
        if (v) {
            if (_wcsicmp(v, L"none") == 0) pc = 0;
            else if (_wcsicmp(v, L"skip") == 0) pc = 1;
            else if (_wcsicmp(v, L"lax") == 0) pc = 2;
            else if (_wcsicmp(v, L"strict") == 0) pc = 3;
        }
        mxSetInt(result, pc);
        return S_OK;
    }
    case 1461: {
        MxSchemaColl* c = mxSxCollNew((MxObj*)s, 0);
        if (c && n) {
            for (int i = 0; i < n->nkids; i++) {
                MxNode* k = n->kids[i];
                if (k->ntype != MX_N_ELEMENT) continue;
                if (mxSxIsElem(k, L"element") || mxSxIsElem(k, L"any") || mxSxIsElem(k, L"sequence")
                    || mxSxIsElem(k, L"choice") || mxSxIsElem(k, L"all") || mxSxIsElem(k, L"group"))
                    mxSxCollAddNode(c, k, mxSxNodeSom(k));
            }
        }
        mxSetObjTake(result, (MxObj*)c);
        return S_OK;
    }
    case 1470: {
        const wchar_t* v = NULL;
        if (n) {
            MxNode* sel = mxSxChild(n, L"selector");
            if (sel) v = mxSxAttr(sel, L"xpath");
        }
        mxSetBstr(result, v ? v : L"");
        return S_OK;
    }
    case 1436: {
        MxSchemaColl* c = mxSxCollNew((MxObj*)s, 1);
        if (c && n) {
            for (int i = 0; i < n->nkids; i++) {
                MxNode* k = n->kids[i];
                if (!mxSxIsElem(k, L"field")) continue;
                const wchar_t* v = mxSxAttr(k, L"xpath");
                if (v) mxSxCollAddStr(c, v);
            }
        }
        mxSetObjTake(result, (MxObj*)c);
        return S_OK;
    }
    case 1466: mxSetObj(result, NULL); return S_OK;
    case 1473: {
        const wchar_t* v = n ? mxSxAttr(n, L"system") : NULL;
        mxSetBstr(result, v ? v : L"");
        return S_OK;
    }
    case 1465: {
        const wchar_t* v = n ? mxSxAttr(n, L"public") : NULL;
        mxSetBstr(result, v ? v : L"");
        return S_OK;
    }
    case 1445: {
        wchar_t* ow = NULL;
        const wchar_t* data = mxArgStr(mxArgAt(dp, 0), &ow);
        int ok = mxSxTypeIsValid(s, n, o, data ? data : L"");
        if (ow) free(ow);
        mxSetBool(result, ok ? -1 : 0);
        return S_OK;
    }
    default: return DISP_E_MEMBERNOTFOUND;
    }
}

static HRESULT mxInvokeSchemaColl(MxSchemaColl* c, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    (void)flags;
    if (c->strMode) {
        switch (dispid) {
        case 0: {
            int idx = mxArgLong(mxArgAt(dp, 0), -1);
            if (idx >= 0 && idx < c->count) mxSetBstr(result, c->strs[idx] ? c->strs[idx] : L"");
            else mxSetBstr(result, L"");
            return S_OK;
        }
        case 1447: mxSetInt(result, c->count); return S_OK;
        case -4: {
            MxEnum* e = mxEnumNew(c->count);
            if (!e) return E_OUTOFMEMORY;
            for (int i = 0; i < c->count; i++) {
                e->items[i].vt = VT_BSTR;
                e->items[i].bstrVal = SysAllocString(c->strs[i] ? c->strs[i] : L"");
            }
            mxSetEnumResult(result, (IEnumVARIANT*)e);
            return S_OK;
        }
        default: return DISP_E_MEMBERNOTFOUND;
        }
    }
    switch (dispid) {
    case 0: {
        int idx = mxArgLong(mxArgAt(dp, 0), -1);
        if (idx >= 0 && idx < c->count) {
            MxSchemaObj* o = mxSxObjNew((MxSchema*)c->owner, c->nodes[idx], c->somTypes[idx], NULL);
            mxSetObjTake(result, (MxObj*)o);
        } else mxSetObj(result, NULL);
        return S_OK;
    }
    case 1447: mxSetInt(result, c->count); return S_OK;
    case 1423: {
        wchar_t* ow = NULL;
        const wchar_t* nm = mxArgStr(mxArgAt(dp, 0), &ow);
        MxNode* hit = NULL;
        int hidx = 0;
        for (int i = 0; i < c->count && nm; i++) {
            MxNode* n = c->nodes[i];
            const wchar_t* a = n ? mxSxAttr(n, L"name") : NULL;
            if (a && mxEq(a, nm)) { hit = n; hidx = i; break; }
        }
        if (ow) free(ow);
        if (hit) mxSetObjTake(result, (MxObj*)mxSxObjNew((MxSchema*)c->owner, hit, c->somTypes[hidx], NULL));
        else mxSetObj(result, NULL);
        return S_OK;
    }
    case 1424: {
        wchar_t* ow0 = NULL;
        wchar_t* ow1 = NULL;
        const wchar_t* nm = mxArgStr(mxArgAt(dp, 0), &ow0);
        const wchar_t* ns = mxArgStr(mxArgAt(dp, 1), &ow1);
        MxNode* hit = NULL;
        int hidx = 0;
        for (int i = 0; i < c->count && nm; i++) {
            MxNode* n = c->nodes[i];
            const wchar_t* a = n ? mxSxAttr(n, L"name") : NULL;
            if (!a || !mxEq(a, nm)) continue;
            if (ns && *ns) {
                MxNode* root = mxSxSchemaRoot((MxSchema*)c->owner, 0);
                const wchar_t* t = root ? mxSxAttr(root, L"targetNamespace") : NULL;
                if (!t || !mxEq(t, ns)) continue;
            }
            hit = n;
            hidx = i;
            break;
        }
        if (ow0) free(ow0);
        if (ow1) free(ow1);
        if (hit) mxSetObjTake(result, (MxObj*)mxSxObjNew((MxSchema*)c->owner, hit, c->somTypes[hidx], NULL));
        else mxSetObj(result, NULL);
        return S_OK;
    }
    case -4: {
        MxEnum* e = mxEnumNew(c->count);
        if (!e) return E_OUTOFMEMORY;
        for (int i = 0; i < c->count; i++) {
            MxSchemaObj* o = mxSxObjNew((MxSchema*)c->owner, c->nodes[i], c->somTypes[i], NULL);
            e->items[i].vt = VT_DISPATCH;
            e->items[i].pdispVal = (IDispatch*)o;
        }
        mxSetEnumResult(result, (IEnumVARIANT*)e);
        return S_OK;
    }
    default: return DISP_E_MEMBERNOTFOUND;
    }
}

static HRESULT mxInvokeSchema(MxSchema* s, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) {
        if (dispid == 1420) s->validateOnLoad = mxArgBool(mxPutVal(dp), 0);
        else if (dispid == 1490) mxSaxSetHandler(&s->declHandler, mxArgObj(mxPutVal(dp)));
        return S_OK;
    }
    switch (dispid) {
    case 6: mxSetInt(result, s->count); return S_OK;
    case 0: { // namespaceURI(index)
        int idx = mxArgLong(mxArgAt(dp, 0), 0);
        if (idx >= 0 && idx < s->count) mxSetBstr(result, s->entries[idx].ns ? s->entries[idx].ns : L"");
        else mxSetBstr(result, L"");
        return S_OK;
    }
    case 3: { // add(namespaceURI, var)
        wchar_t* ow = NULL; const wchar_t* ns = mxArgStr(mxArgAt(dp, 0), &ow);
        VARIANT* v = mxArgAt(dp, 1);
        MxNode* node = NULL;
        void* obj = mxArgObj(v);
        if (obj && (((MxObj*)obj)->kind == MX_K_DOC || ((MxObj*)obj)->kind == MX_K_NODE)) {
            node = (MxNode*)obj;
            mxAddRef((MxObj*)node);
        } else {
            wchar_t* ow2 = NULL; const wchar_t* path = mxArgStr(v, &ow2);
            if (path) {
                wchar_t* txt = (path[0] == L'<') ? mxDup(path) : mxReadFileText(path, NULL);
                if (txt) {
                    MxDoc* d = mxNewDoc();
                    if (d) {
                        if (mxParseIntoDoc(d, txt)) {
                            node = (MxNode*)d;
                            mxAddRef((MxObj*)node);
                        }
                        mxRelease((MxObj*)d);
                    }
                    free(txt);
                }
            }
            if (ow2) free(ow2);
        }
        if (ns) {
            int found = -1;
            for (int i = 0; i < s->count; i++) if (mxEq(s->entries[i].ns, ns)) { found = i; break; }
            if (found >= 0) {
                if (s->entries[found].node) mxRelease((MxObj*)s->entries[found].node);
                s->entries[found].node = node;
            } else if (s->count < 64) {
                s->entries[s->count].ns = mxDup(ns);
                s->entries[s->count].node = node;
                s->count++;
            }
        }
        if (ow) free(ow);
        mxSetEmpty(result);
        return S_OK;
    }
    case 4: { // get(namespaceURI)
        wchar_t* ow = NULL; const wchar_t* ns = mxArgStr(mxArgAt(dp, 0), &ow);
        MxNode* hit = NULL;
        if (ns) {
            for (int i = 0; i < s->count; i++) {
                if (mxEq(s->entries[i].ns, ns)) {
                    hit = s->entries[i].node;
                    if (hit && hit->ntype == MX_N_DOCUMENT) {
                        for (int k = 0; k < hit->nkids; k++) if (hit->kids[k]->ntype == MX_N_ELEMENT) { hit = hit->kids[k]; break; }
                    }
                    break;
                }
            }
        }
        if (ow) free(ow);
        mxSetObj(result, hit ? (MxObj*)hit : NULL);
        return S_OK;
    }
    case 5: { // remove(namespaceURI)
        wchar_t* ow = NULL; const wchar_t* ns = mxArgStr(mxArgAt(dp, 0), &ow);
        if (ns) {
            for (int i = 0; i < s->count; i++) {
                if (mxEq(s->entries[i].ns, ns)) {
                    free(s->entries[i].ns);
                    if (s->entries[i].node) mxRelease((MxObj*)s->entries[i].node);
                    for (int k = i; k < s->count - 1; k++) s->entries[k] = s->entries[k + 1];
                    s->count--;
                    break;
                }
            }
        }
        if (ow) free(ow);
        mxSetEmpty(result);
        return S_OK;
    }
    case 8: { // addCollection(other)
        void* obj = mxArgObj(mxArgAt(dp, 0));
        if (obj && ((MxObj*)obj)->kind == MX_K_SCHEMA) {
            MxSchema* o = (MxSchema*)obj;
            for (int i = 0; i < o->count && s->count < 64; i++) {
                int found = -1;
                for (int k = 0; k < s->count; k++) if (mxEq(s->entries[k].ns, o->entries[i].ns)) { found = k; break; }
                if (found >= 0) {
                    if (s->entries[found].node) mxRelease((MxObj*)s->entries[found].node);
                    s->entries[found].node = o->entries[i].node;
                    if (s->entries[found].node) mxAddRef((MxObj*)s->entries[found].node);
                } else {
                    s->entries[s->count].ns = mxDup(o->entries[i].ns);
                    s->entries[s->count].node = o->entries[i].node;
                    if (s->entries[s->count].node) mxAddRef((MxObj*)s->entries[s->count].node);
                    s->count++;
                }
            }
        }
        mxSetEmpty(result);
        return S_OK;
    }
    case 1419: { // validate: minimal XSD structural check of every registered schema
        wchar_t reason[256];
        reason[0] = 0;
        for (int i = 0; i < s->count; i++) {
            MxNode* root = mxSxSchemaRoot(s, i);
            if (!mxSxCheckSchemaDoc(s, root, reason, 256)) {
                extern void vb6_RaiseError(int32_t errNum, BSTR description);
                vb6_RaiseError((int32_t)0xC00CE508, SysAllocString(reason));
                break;
            }
        }
        if (s->declHandler) {
            for (int i = 0; i < s->count; i++) {
                MxNode* root = mxSxSchemaRoot(s, i);
                if (!root) continue;
                for (int k = 0; k < root->nkids; k++) {
                    MxNode* c = root->kids[k];
                    if (!mxSxIsElem(c, L"element")) continue;
                    MxSchemaObj* eo = mxSxObjNew(s, c, MX_SOM_ELEMENT, NULL);
                    if (!eo) continue;
                    VARIANT arg;
                    VariantInit(&arg);
                    arg.vt = VT_DISPATCH;
                    arg.pdispVal = (IDispatch*)eo;
                    mxSaxInvoke(s->declHandler, 1403, L"schemaElementDecl", 1, &arg, NULL);
                    mxRelease((MxObj*)eo);
                }
            }
        }
        mxSetEmpty(result);
        return S_OK;
    }
    case 1420: mxSetBool(result, s->validateOnLoad ? -1 : 0); return S_OK;
    case 1490: mxSetExtObj(result, s->declHandler); return S_OK;
    case 1421: { // getSchema(namespaceURI)
        wchar_t* ow = NULL;
        const wchar_t* ns = mxArgStr(mxArgAt(dp, 0), &ow);
        MxNode* root = NULL;
        if (ns) {
            for (int i = 0; i < s->count; i++) {
                if (mxEq(s->entries[i].ns, ns)) { root = mxSxSchemaRoot(s, i); break; }
            }
        } else if (s->count > 0) root = mxSxSchemaRoot(s, 0);
        if (ow) free(ow);
        mxSetObjTake(result, root ? (MxObj*)mxSxObjNew(s, root, MX_SOM_SCHEMA, NULL) : NULL);
        return S_OK;
    }
    case 1422: { // getDeclaration(node)
        void* obj = mxArgObj(mxArgAt(dp, 0));
        MxNode* node = NULL;
        if (obj) {
            int k = ((MxObj*)obj)->kind;
            if (k == MX_K_NODE || k == MX_K_DOC || k == MX_K_LEGELEM || k == MX_K_LEGDOC) node = (MxNode*)obj;
        }
        if (node && node->ntype == MX_N_DOCUMENT) {
            MxNode* r = NULL;
            for (int i = 0; i < node->nkids; i++)
                if (node->kids[i] && node->kids[i]->ntype == MX_N_ELEMENT) { r = node->kids[i]; break; }
            node = r;
        }
        MxSchemaObj* out = NULL;
        if (node) {
            if (node->ntype == MX_N_ELEMENT) {
                const wchar_t* nm = mxSxAttr(node, L"name");
                if (nm && *nm) {
                    MxNode* d = mxSxFindGlobal(s, L"element", nm);
                    if (d) out = mxSxObjNew(s, d, MX_SOM_ELEMENT, NULL);
                    if (!out) { d = mxSxFindGlobal(s, L"complexType", nm); if (d) out = mxSxObjNew(s, d, MX_SOM_COMPLEXTYPE, NULL); }
                    if (!out) { d = mxSxFindGlobal(s, L"simpleType", nm); if (d) out = mxSxObjNew(s, d, MX_SOM_SIMPLETYPE, NULL); }
                }
            } else if (node->ntype == MX_N_ATTR) {
                const wchar_t* nm = node->name;
                if (nm && *nm) {
                    MxNode* d = mxSxFindGlobal(s, L"attribute", mxSxLocal(nm));
                    if (d) out = mxSxObjNew(s, d, MX_SOM_ATTRIBUTE, NULL);
                }
            }
        }
        mxSetObjTake(result, (MxObj*)out);
        return S_OK;
    }
    case -4: return mxEnumFromStrings(s, result);
    default: return DISP_E_MEMBERNOTFOUND;
    }
}

static HRESULT mxInvokeImpl(MxImpl* im, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    (void)im; (void)flags;
    if (dispid == 145) { // hasFeature
        wchar_t* ow0 = NULL; wchar_t* ow1 = NULL;
        const wchar_t* f = mxArgStr(mxArgAt(dp, 0), &ow0);
        const wchar_t* v = mxArgStr(mxArgAt(dp, 1), &ow1);
        (void)v;
        int ok = 0;
        if (f && (_wcsicmp(f, L"XML") == 0 || _wcsicmp(f, L"DOM") == 0 || _wcsicmp(f, L"MSXML") == 0 ||
                  _wcsicmp(f, L"XSLT") == 0 || _wcsicmp(f, L"Core") == 0)) ok = -1;
        if (ow0) free(ow0);
        if (ow1) free(ow1);
        mxSetBool(result, ok);
        return S_OK;
    }
    return DISP_E_MEMBERNOTFOUND;
}

static HRESULT mxInvokeWriter(MxWriter* w, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) {
        VARIANT* v = mxPutVal(dp);
        switch (dispid) {
        case 1385: { // output =
            wchar_t* ow = NULL; const wchar_t* s = mxArgStr(v, &ow);
            if (s) { mxBufFree(&w->buf); mxBufPut(&w->buf, s); }
            if (ow) free(ow);
            return S_OK;
        }
        case 1387: { wchar_t* ow = NULL; const wchar_t* s = mxArgStr(v, &ow); if (s) mxSetStr(&w->encoding, s); if (ow) free(ow); return S_OK; }
        case 1388: w->bom = mxArgBool(v, 0); return S_OK;
        case 1389: w->indent = mxArgBool(v, 0); return S_OK;
        case 1390: w->standalone = mxArgBool(v, 0) ? 1 : 0; return S_OK;
        case 1391: w->omitDecl = mxArgBool(v, 0) ? 1 : 0; return S_OK;
        case 1392: { wchar_t* ow = NULL; const wchar_t* s = mxArgStr(v, &ow); if (s) mxSetStr(&w->version, s); if (ow) free(ow); return S_OK; }
        case 1393: w->disableEsc = mxArgBool(v, 0) ? 1 : 0; return S_OK;
        default: return S_OK;
        }
    }
    switch (dispid) {
    case 1385: mxSetBstr(result, w->buf.p ? w->buf.p : L""); return S_OK;
    case 1387: mxSetBstr(result, w->encoding ? w->encoding : L"UTF-8"); return S_OK;
    case 1388: mxSetBool(result, w->bom ? -1 : 0); return S_OK;
    case 1389: mxSetBool(result, w->indent ? -1 : 0); return S_OK;
    case 1390: mxSetBool(result, w->standalone ? -1 : 0); return S_OK;
    case 1391: mxSetBool(result, w->omitDecl ? -1 : 0); return S_OK;
    case 1392: mxSetBstr(result, w->version ? w->version : L"1.0"); return S_OK;
    case 1393: mxSetBool(result, w->disableEsc ? -1 : 0); return S_OK;
    case 1394: mxWriterFlushStartTag(w); mxSetEmpty(result); return S_OK; // flush
    case 1323: mxWriterStartDoc(w); mxSetEmpty(result); return S_OK;
    case 1324: mxWriterFlushStartTag(w); mxSetEmpty(result); return S_OK;
    case 1325: case 1326: mxSetEmpty(result); return S_OK;
    case 1327: { // startElement(ns, local, qname, attrs)
        wchar_t* ow1 = NULL; wchar_t* ow2 = NULL;
        const wchar_t* loc = mxArgStr(mxArgAt(dp, 1), &ow1);
        const wchar_t* qn = mxArgStr(mxArgAt(dp, 2), &ow2);
        const wchar_t* nm = (qn && qn[0]) ? qn : (loc ? loc : L"");
        mxWriterStartElem(w, nm);
        void* attrs = mxArgObj(mxArgAt(dp, 3));
        if (attrs && ((MxObj*)attrs)->kind == MX_K_ATTRMAP) {
            MxNode* el = ((MxAttrMap*)attrs)->elem;
            if (el) {
                for (int i = 0; i < el->nattrs; i++) {
                    MxNode* a = el->attrs[i];
                    if (a) mxWriterAttr(w, a->name ? a->name : L"", a->value ? a->value : L"");
                }
            }
        }
        if (ow1) free(ow1);
        if (ow2) free(ow2);
        mxSetEmpty(result);
        return S_OK;
    }
    case 1328: { // endElement(ns, local, qname)
        wchar_t* ow1 = NULL; wchar_t* ow2 = NULL;
        const wchar_t* loc = mxArgStr(mxArgAt(dp, 1), &ow1);
        const wchar_t* qn = mxArgStr(mxArgAt(dp, 2), &ow2);
        const wchar_t* nm = (qn && qn[0]) ? qn : (loc ? loc : L"");
        mxWriterEndElem(w, nm);
        if (ow1) free(ow1);
        if (ow2) free(ow2);
        mxSetEmpty(result);
        return S_OK;
    }
    case 1329: case 1330: { // characters / ignorableWhitespace
        wchar_t* ow = NULL; const wchar_t* s = mxArgStr(mxArgAt(dp, 0), &ow);
        if (s) mxWriterChars(w, s);
        if (ow) free(ow);
        mxSetEmpty(result);
        return S_OK;
    }
    case 1331: { // processingInstruction(target, data)
        mxWriterFlushStartTag(w);
        wchar_t* ow0 = NULL; wchar_t* ow1 = NULL;
        const wchar_t* t = mxArgStr(mxArgAt(dp, 0), &ow0);
        const wchar_t* s = mxArgStr(mxArgAt(dp, 1), &ow1);
        mxBufPut(&w->buf, L"<?");
        mxBufPut(&w->buf, t ? t : L"pi");
        if (s && s[0]) { mxBufPutC(&w->buf, L' '); mxBufPut(&w->buf, s); }
        mxBufPut(&w->buf, L"?>");
        if (ow0) free(ow0);
        if (ow1) free(ow1);
        mxSetEmpty(result);
        return S_OK;
    }
    case 1332: mxSetEmpty(result); return S_OK;
    case 1322: mxSetObj(result, NULL); return S_OK;
    default: return DISP_E_MEMBERNOTFOUND;
    }
}

// ===========================================================================
// XMLHTTP / ServerXMLHTTP Invoke
// ===========================================================================

static void mxSetByteArray(VARIANT* r, const unsigned char* data, DWORD len) {
    if (!r) return;
    VariantInit(r);
    SAFEARRAY* sa = SafeArrayCreateVector(VT_UI1, 0, len);
    if (!sa) return;
    if (len > 0 && data) {
        void* p = NULL;
        if (SUCCEEDED(SafeArrayAccessData(sa, &p)) && p) {
            memcpy(p, data, len);
            SafeArrayUnaccessData(sa);
        }
    }
    r->vt = VT_ARRAY | VT_UI1;
    r->parray = sa;
}

static wchar_t* mxXhrResponseText(MxXhr* x) {
    if (!x->respText) x->respText = mxDecodeHttpBody(x->body, x->bodyLen, x->respHeaders);
    return x->respText ? x->respText : L"";
}

static void mxXhrAddHeader(MxXhr* x, const wchar_t* name, const wchar_t* value) {
    if (!name) return;
    mxBufPut(&x->reqHeaders, name);
    mxBufPut(&x->reqHeaders, L": ");
    mxBufPut(&x->reqHeaders, value ? value : L"");
    mxBufPut(&x->reqHeaders, L"\r\n");
}

static wchar_t* mxXhrGetHeader(MxXhr* x, const wchar_t* name) {
    if (!name || !x->respHeaders) return mxDup(L"");
    const wchar_t* p = x->respHeaders;
    size_t nlen = wcslen(name);
    while (*p) {
        const wchar_t* eol = wcschr(p, L'\n');
        int lineLen = eol ? (int)(eol - p) : (int)wcslen(p);
        if (lineLen > (int)nlen && _wcsnicmp(p, name, nlen) == 0 && p[nlen] == L':') {
            const wchar_t* v = p + nlen + 1;
            int vlen = lineLen - (int)nlen - 1;
            while (vlen > 0 && (*v == L' ' || *v == L'\t')) { v++; vlen--; }
            while (vlen > 0 && (v[vlen - 1] == L'\r' || v[vlen - 1] == L' ' || v[vlen - 1] == L'\t')) vlen--;
            return mxDupN(v, vlen);
        }
        if (!eol) break;
        p = eol + 1;
    }
    return mxDup(L"");
}

static HRESULT mxInvokeXhr(MxXhr* x, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) {
        if (dispid == 14) { // onreadystatechange = object (script callback; not a connect point)
            void* o = mxArgObj(mxPutVal(dp));
            if (x->rsCallback) { IUnknown* old = (IUnknown*)x->rsCallback; x->rsCallback = NULL; old->lpVtbl->Release(old); }
            if (o) { x->rsCallback = o; ((IUnknown*)o)->lpVtbl->AddRef((IUnknown*)o); }
            return S_OK;
        }
        return S_OK;
    }
    switch (dispid) {
    case 1: { // open(method, url, async, user, password)
        wchar_t* ow0 = NULL; wchar_t* ow1 = NULL; wchar_t* ow3 = NULL; wchar_t* ow4 = NULL;
        const wchar_t* m = mxArgStr(mxArgAt(dp, 0), &ow0);
        const wchar_t* u = mxArgStr(mxArgAt(dp, 1), &ow1);
        int async = mxArgBool(mxArgAt(dp, 2), 0);
        const wchar_t* user = mxArgStr(mxArgAt(dp, 3), &ow3);
        const wchar_t* pass = mxArgStr(mxArgAt(dp, 4), &ow4);
        mxSetStr(&x->method, m ? m : L"GET");
        mxSetStr(&x->url, u ? u : L"");
        x->async = async;
        if (user && user[0]) mxSetStr(&x->user, user);
        if (pass && pass[0]) mxSetStr(&x->pass, pass);
        x->opened = 1;
        mxXhrSetReady(x, 1);
        if (ow0) free(ow0); if (ow1) free(ow1); if (ow3) free(ow3); if (ow4) free(ow4);
        mxSetEmpty(result);
        return S_OK;
    }
    case 2: { // setRequestHeader
        wchar_t* ow0 = NULL; wchar_t* ow1 = NULL;
        const wchar_t* n = mxArgStr(mxArgAt(dp, 0), &ow0);
        const wchar_t* v = mxArgStr(mxArgAt(dp, 1), &ow1);
        mxXhrAddHeader(x, n, v);
        if (ow0) free(ow0); if (ow1) free(ow1);
        mxSetEmpty(result);
        return S_OK;
    }
    case 3: { // getResponseHeader
        wchar_t* ow = NULL; const wchar_t* n = mxArgStr(mxArgAt(dp, 0), &ow);
        wchar_t* v = mxXhrGetHeader(x, n ? n : L"");
        if (ow) free(ow);
        mxSetBstrTake(result, SysAllocString(v ? v : L""));
        free(v);
        return S_OK;
    }
    case 4: // getAllResponseHeaders
        mxSetBstr(result, x->respHeaders ? x->respHeaders : L"");
        return S_OK;
    case 5: { // send(body)
        unsigned char* body = NULL;
        DWORD bodyLen = 0;
        const wchar_t* contentType = NULL;
        VARIANT* bv = mxArgAt(dp, 0);
        if (bv && bv->vt == VT_BSTR && bv->bstrVal) {
            int n = WideCharToMultiByte(CP_UTF8, 0, bv->bstrVal, -1, NULL, 0, NULL, NULL);
            if (n > 1) {
                bodyLen = (DWORD)(n - 1);
                body = (unsigned char*)malloc(bodyLen + 1);
                if (body) WideCharToMultiByte(CP_UTF8, 0, bv->bstrVal, -1, (char*)body, n, NULL, NULL);
            }
            if (!(x->reqHeaders.p && wcsstr(x->reqHeaders.p, L"Content-Type")))
                contentType = L"application/x-www-form-urlencoded";
        } else if (bv && (bv->vt & VT_ARRAY) && bv->parray) {
            SAFEARRAY* sa = bv->parray;
            if (sa->cDims == 1 && (sa->fFeatures & FADF_BSTR) == 0) {
                LONG lb = sa->rgsabound[0].lLbound;
                LONG cnt = (LONG)sa->rgsabound[0].cElements;
                if (cnt > 0) {
                    bodyLen = (DWORD)cnt;
                    body = (unsigned char*)malloc(bodyLen);
                    if (body) {
                        void* p = NULL;
                        if (SUCCEEDED(SafeArrayAccessData(sa, &p)) && p) {
                            memcpy(body, p, bodyLen);
                            SafeArrayUnaccessData(sa);
                        } else { free(body); body = NULL; bodyLen = 0; }
                    }
                }
                (void)lb;
            }
        }
        x->aborted = 0;
        mxXhrSetReady(x, 2);
        if (x->async) {
            MxXhrAsyncArg* a = (MxXhrAsyncArg*)calloc(1, sizeof(MxXhrAsyncArg));
            HANDLE th = NULL;
            if (a) {
                a->x = x;
                a->body = body;
                a->bodyLen = bodyLen;
                a->contentType = contentType;
                mxAddRef((MxObj*)x);
                if (x->doneEvent) ResetEvent(x->doneEvent);
                InterlockedExchange(&x->asyncRunning, 1);
                th = CreateThread(NULL, 0, mxXhrAsyncProc, a, 0, NULL);
                if (th) CloseHandle(th);
            }
            if (!th) {
                if (a) { InterlockedExchange(&x->asyncRunning, 0); mxRelease((MxObj*)x); free(a); }
                mxXhrSendWorker(x, body, bodyLen, contentType);
                free(body);
            }
        } else {
            mxXhrSendWorker(x, body, bodyLen, contentType);
            free(body);
        }
        mxSetEmpty(result);
        return S_OK;
    }
    case 6: x->aborted = 1; mxXhrSetReady(x, 0); mxSetEmpty(result); return S_OK;
    case 7: mxSetInt(result, (int)x->status); return S_OK;
    case 8: mxSetBstr(result, x->statusText ? x->statusText : L""); return S_OK;
    case 9: { // responseXML
        if (!x->responseXML) {
            wchar_t* txt = mxXhrResponseText(x);
            if (txt && txt[0]) {
                MxDoc* d = mxNewDoc();
                if (d) {
                    if (mxParseIntoDoc(d, txt)) {
                        d->base.base.persistent = 1;
                        d->base.base.owner = (MxObj*)x;
                        x->responseXML = (MxObj*)d;
                    } else {
                        mxRelease((MxObj*)d);
                    }
                }
            }
        }
        mxSetObj(result, x->responseXML);
        return S_OK;
    }
    case 10: mxSetBstr(result, mxXhrResponseText(x)); return S_OK;
    case 11: mxSetByteArray(result, x->body, x->bodyLen); return S_OK;
    case 12: { // responseStream -> IStream over the response body bytes
        IStream* st = NULL;
        if (SUCCEEDED(CreateStreamOnHGlobal(NULL, TRUE, &st)) && st) {
            if (x->body && x->bodyLen > 0) {
                ULONG wr = 0;
                st->lpVtbl->Write(st, x->body, x->bodyLen, &wr);
            }
            LARGE_INTEGER zero;
            zero.QuadPart = 0;
            st->lpVtbl->Seek(st, zero, STREAM_SEEK_SET, NULL);
            if (result) {
                VariantInit(result);
                result->vt = VT_UNKNOWN;
                result->punkVal = (IUnknown*)st;
            } else {
                ((IUnknown*)st)->lpVtbl->Release((IUnknown*)st);
            }
        } else {
            mxSetObj(result, NULL);
        }
        return S_OK;
    }
    case 13: mxSetInt(result, x->readyState); return S_OK;
    case 14:
        if (x->rsCallback) {
            mxSetEmpty(result);
            if (result) {
                ((IUnknown*)x->rsCallback)->lpVtbl->AddRef((IUnknown*)x->rsCallback);
                result->vt = VT_DISPATCH;
                result->pdispVal = (IDispatch*)x->rsCallback;
            }
        } else {
            mxSetObj(result, NULL);
        }
        return S_OK;
    case 15: // setTimeouts(resolve, connect, send, receive)
        x->timeouts[0] = mxArgLong(mxArgAt(dp, 0), x->timeouts[0]);
        x->timeouts[1] = mxArgLong(mxArgAt(dp, 1), x->timeouts[1]);
        x->timeouts[2] = mxArgLong(mxArgAt(dp, 2), x->timeouts[2]);
        x->timeouts[3] = mxArgLong(mxArgAt(dp, 3), x->timeouts[3]);
        mxSetEmpty(result);
        return S_OK;
    case 16: { // waitForResponse([timeoutInSeconds])
        if (!x->async) { mxSetBool(result, x->readyState == 4 ? -1 : 0); return S_OK; }
        LONG secs = -1;
        VARIANT* a0 = mxArgAt(dp, 0);
        if (a0 && a0->vt != VT_ERROR && a0->vt != VT_EMPTY && a0->vt != VT_NULL) secs = mxArgLong(a0, -1);
        DWORD ms = (secs < 0) ? INFINITE : (DWORD)secs * 1000u;
        DWORD wr = x->doneEvent ? WaitForSingleObject(x->doneEvent, ms) : WAIT_FAILED;
        mxSetBool(result, wr == WAIT_OBJECT_0 ? -1 : 0);
        return S_OK;
    }
    case 17: { // getOption(option)
        int opt = mxArgLong(mxArgAt(dp, 0), 0);
        if (opt == -1) { mxSetBstr(result, x->url ? x->url : L""); return S_OK; }
        if (opt >= 0 && opt < 8 && x->hasOptions) { mxSetInt(result, x->options[opt]); return S_OK; }
        if (opt == 1) { mxSetBool(result, 0); return S_OK; }
        mxSetInt(result, 0);
        return S_OK;
    }
    case 18: { // setOption(option, value)
        int opt = mxArgLong(mxArgAt(dp, 0), 0);
        if (opt >= 0 && opt < 8) {
            x->options[opt] = mxArgLong(mxArgAt(dp, 1), 0);
            x->hasOptions = 1;
        }
        mxSetEmpty(result);
        return S_OK;
    }
    case 19: { // setProxy(setting, server, bypass)
        x->proxySetting = mxArgLong(mxArgAt(dp, 0), x->proxySetting);
        wchar_t* ow1 = NULL; wchar_t* ow2 = NULL;
        const wchar_t* srv = mxArgStr(mxArgAt(dp, 1), &ow1);
        const wchar_t* byp = mxArgStr(mxArgAt(dp, 2), &ow2);
        if (srv) mxSetStr(&x->proxyServer, srv);
        if (byp) mxSetStr(&x->proxyBypass, byp);
        if (ow1) free(ow1); if (ow2) free(ow2);
        mxSetEmpty(result);
        return S_OK;
    }
    case 20: { // setProxyCredentials(user, pass)
        wchar_t* ow0 = NULL; wchar_t* ow1 = NULL;
        const wchar_t* u = mxArgStr(mxArgAt(dp, 0), &ow0);
        const wchar_t* p = mxArgStr(mxArgAt(dp, 1), &ow1);
        if (u) mxSetStr(&x->proxyUser, u);
        if (p) mxSetStr(&x->proxyPass, p);
        if (ow0) free(ow0); if (ow1) free(ow1);
        mxSetEmpty(result);
        return S_OK;
    }
    default:
        return DISP_E_MEMBERNOTFOUND;
    }
}

// ===========================================================================
// XSLTemplate / XSLProcessor Invoke
// ===========================================================================

static HRESULT mxInvokeXslTpl(MxXslTpl* t, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) {
        if (dispid == 2) {
            MxNode* n = (MxNode*)mxArgObj(mxPutVal(dp));
            if (n && (((MxObj*)n)->kind == MX_K_DOC || ((MxObj*)n)->kind == MX_K_NODE)) {
                if (t->stylesheet) mxRelease((MxObj*)t->stylesheet);
                t->stylesheet = n;
                mxAddRef((MxObj*)n);
            }
        }
        return S_OK;
    }
    switch (dispid) {
    case 2: mxSetObj(result, t->stylesheet ? (MxObj*)t->stylesheet : NULL); return S_OK;
    case 3: { // createProcessor
        MxXslProc* p = (MxXslProc*)mxNewObj(MX_K_XSLPROC, sizeof(MxXslProc));
        if (p) {
            p->stylesheet = t->stylesheet;
            if (p->stylesheet) mxAddRef((MxObj*)p->stylesheet);
            p->ownerTemplate = (MxObj*)t;
            mxAddRef((MxObj*)t);
            p->readyState = t->stylesheet ? 2 : 0;
        }
        mxSetObjTake(result, (MxObj*)p);
        return S_OK;
    }
    default:
        return DISP_E_MEMBERNOTFOUND;
    }
}

static HRESULT mxInvokeXslProc(MxXslProc* p, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) {
        VARIANT* v = mxPutVal(dp);
        if (dispid == 2) { // input =
            MxNode* n = (MxNode*)mxArgObj(v);
            if (n && (((MxObj*)n)->kind == MX_K_DOC || ((MxObj*)n)->kind == MX_K_NODE)) {
                if (p->input) mxRelease((MxObj*)p->input);
                p->input = n;
                mxAddRef((MxObj*)n);
                p->readyState = p->stylesheet ? 2 : 0;
            }
            return S_OK;
        }
        if (dispid == 7) { // output =
            wchar_t* ow = NULL; const wchar_t* s = mxArgStr(v, &ow);
            if (s) mxSetStr(&p->outText, s);
            if (ow) free(ow);
            return S_OK;
        }
        if (dispid == 13) { // stylesheet =
            MxNode* n = (MxNode*)mxArgObj(v);
            if (n && (((MxObj*)n)->kind == MX_K_DOC || ((MxObj*)n)->kind == MX_K_NODE)) {
                if (p->stylesheet) mxRelease((MxObj*)p->stylesheet);
                p->stylesheet = n;
                mxAddRef((MxObj*)n);
            }
            return S_OK;
        }
        return S_OK;
    }
    switch (dispid) {
    case 2: mxSetObj(result, p->input ? (MxObj*)p->input : NULL); return S_OK;
    case 3: mxSetObj(result, p->ownerTemplate ? p->ownerTemplate : NULL); return S_OK;
    case 4: { // setStartMode(mode, uri)
        wchar_t* ow0 = NULL; wchar_t* ow1 = NULL;
        const wchar_t* m = mxArgStr(mxArgAt(dp, 0), &ow0);
        const wchar_t* u = mxArgStr(mxArgAt(dp, 1), &ow1);
        if (m) mxSetStr(&p->startModeStr, m);
        if (u) mxSetStr(&p->startModeUri, u);
        if (ow0) free(ow0); if (ow1) free(ow1);
        mxSetEmpty(result);
        return S_OK;
    }
    case 5: mxSetBstr(result, p->startModeStr ? p->startModeStr : L""); return S_OK;
    case 6: mxSetBstr(result, p->startModeUri ? p->startModeUri : L""); return S_OK;
    case 7: // output
        if (p->outText) mxSetBstr(result, p->outText);
        else mxSetEmpty(result);
        return S_OK;
    case 8: { // transform
        if (!p->input || !p->stylesheet) { mxSetBool(result, 0); return S_OK; }
        wchar_t* out = mxTransformAlloc(p->input, p->stylesheet);
        free(p->outText);
        p->outText = out ? out : mxDup(L"");
        p->readyState = 4;
        // if output object is a DOMDocument, parse into it
        mxSetBool(result, -1);
        return S_OK;
    }
    case 9: free(p->outText); p->outText = NULL; p->readyState = p->input ? 2 : 0; mxSetEmpty(result); return S_OK;
    case 10: mxSetInt(result, p->readyState); return S_OK;
    case 11: case 21: { // addParameter / setParameter(name, value, [ns])
        wchar_t* ow0 = NULL; wchar_t* ow1 = NULL;
        const wchar_t* nm = mxArgStr(mxArgAt(dp, 0), &ow0);
        const wchar_t* val = mxArgStr(mxArgAt(dp, 1), &ow1);
        if (nm) mxVarSet(&p->vars, nm, val ? val : L"");
        if (ow0) free(ow0); if (ow1) free(ow1);
        mxSetEmpty(result);
        return S_OK;
    }
    case 12: // addObject
        mxSetEmpty(result);
        return S_OK;
    case 13: mxSetObj(result, p->stylesheet ? (MxObj*)p->stylesheet : NULL); return S_OK;
    case 22: // setProperty
        mxSetEmpty(result);
        return S_OK;
    default:
        return DISP_E_MEMBERNOTFOUND;
    }
}

// ===========================================================================
// IDispatch plumbing
// ===========================================================================

static HRESULT STDMETHODCALLTYPE mx_QI(IUnknown* This, REFIID riid, void** ppv) {
    if (!ppv) return E_POINTER;
    *ppv = NULL;
    if (riid) {
        if (IsEqualIID(riid, &IID_MxCpc)) {
            if (((MxObj*)This)->kind == MX_K_DOC) { *ppv = &((MxDoc*)This)->cpc; return S_OK; }
            return E_NOINTERFACE;
        }
        if (IsEqualIID(riid, &IID_MxCp)) {
            if (((MxObj*)This)->kind == MX_K_DOC) { *ppv = &((MxDoc*)This)->cp; return S_OK; }
            return E_NOINTERFACE;
        }
    }
    *ppv = This;
    mxAddRef((MxObj*)This);
    return S_OK;
}
static ULONG STDMETHODCALLTYPE mx_AddRef(IUnknown* This) {
    MxObj* o = (MxObj*)This;
    if (!o) return 0;
    LONG r = InterlockedIncrement(&o->ref);
    if (o->persistent && r >= 2) mxPinOwner(o);
    return (ULONG)r;
}
static ULONG STDMETHODCALLTYPE mx_Release(IUnknown* This) {
    MxObj* o = (MxObj*)This;
    if (!o) return 0;
    if (o->persistent) {
        LONG r = InterlockedDecrement(&o->ref);
        if (r < 1) InterlockedExchange(&o->ref, 1);
        if (r <= 1) mxUnpinOwner(o);
        return (ULONG)(r < 1 ? 1 : r);
    }
    LONG r = InterlockedDecrement(&o->ref);
    if (r <= 0) { mxFreeObj(o); return 0; }
    return (ULONG)r;
}
static HRESULT STDMETHODCALLTYPE mx_GetTypeInfoCount(IDispatch* This, UINT* p) {
    (void)This;
    if (p) *p = 0;
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE mx_GetTypeInfo(IDispatch* This, UINT i, LCID l, ITypeInfo** p) {
    (void)This; (void)i; (void)l;
    if (p) *p = NULL;
    return E_NOTIMPL;
}
static HRESULT STDMETHODCALLTYPE mx_GetIDsOfNames(IDispatch* This, REFIID riid, LPOLESTR* names,
                                                  UINT cNames, LCID lcid, DISPID* dispids) {
    (void)riid; (void)lcid;
    MxObj* o = (MxObj*)This;
    if (!names || !dispids) return E_POINTER;
    for (UINT i = 0; i < cNames; i++) {
        int d = mxLookupName(o->kind, names[i]);
        dispids[i] = (d == MX_DID_NONE) ? DISPID_UNKNOWN : (DISPID)d;
    }
    return S_OK;
}

// ===========================================================================
// b968: MXNamespaceManager / XMLParser / legacy MSXML 1.0 SOM (Msxml)
// ===========================================================================

static int mxNsPrefixEq(const wchar_t* a, const wchar_t* b) {
    if (!a) a = L"";
    if (!b) b = L"";
    return wcscmp(a, b) == 0;
}

static wchar_t* mxUpperDup(const wchar_t* s) {
    if (!s) return NULL;
    size_t n = wcslen(s);
    wchar_t* d = (wchar_t*)malloc((n + 1) * sizeof(wchar_t));
    if (!d) return NULL;
    for (size_t i = 0; i < n; i++) {
        wchar_t c = s[i];
        if (c >= L'a' && c <= L'z') c = (wchar_t)(c - L'a' + L'A');
        d[i] = c;
    }
    d[n] = 0;
    return d;
}

static void mxLegDocFreeExtra(MxLegDoc* ld) {
    if (!ld) return;
    free(ld->charset); ld->charset = NULL;
    free(ld->mimeType); ld->mimeType = NULL;
    free(ld->doctypeName); ld->doctypeName = NULL;
    free(ld->dtdURL); ld->dtdURL = NULL;
    free(ld->modDate); ld->modDate = NULL;
    free(ld->updDate); ld->updDate = NULL;
}

static MxLegDoc* mxNewLegDoc(void) {
    MxLegDoc* ld = (MxLegDoc*)calloc(1, sizeof(MxLegDoc));
    if (!ld) return NULL;
    MxDoc* d = &ld->doc;
    d->base.base.lpVtbl = &g_mxVtbl;
    d->base.base.ref = 1;
    d->base.base.kind = MX_K_LEGDOC;
    d->base.ntype = MX_N_DOCUMENT;
    d->base.doc = d;
    d->base.specified = 1;
    d->preserveWhiteSpace = 0;
    d->validateOnParse = 1;
    d->resolveExternals = 0;
    d->selLanguage = mxDup(L"XPath");
    ld->charset = mxDup(L"UTF-8");
    ld->mimeType = mxDup(L"text/xml");
    ld->legReady = 0;
    mxRegisterDoc(d);
    return ld;
}

static void mxLegMarkTree(MxNode* n) {
    if (!n) return;
    if (n->ntype != MX_N_DOCUMENT && n->base.kind == MX_K_NODE) n->base.kind = MX_K_LEGELEM;
    for (int i = 0; i < n->nkids; i++) mxLegMarkTree(n->kids[i]);
    for (int i = 0; i < n->nattrs; i++) mxLegMarkTree(n->attrs[i]);
}

static void mxLegUpperTree(MxNode* n) {
    if (!n) return;
    if (n->name) {
        wchar_t* u = mxUpperDup(n->name);
        if (u) { free(n->name); n->name = u; }
    }
    for (int i = 0; i < n->nkids; i++) mxLegUpperTree(n->kids[i]);
    for (int i = 0; i < n->nattrs; i++) mxLegUpperTree(n->attrs[i]);
}

static MxNode* mxLegNewNode(MxLegDoc* ld, int ntype, const wchar_t* name, const wchar_t* value) {
    MxNode* n = mxNewNode(ntype);
    if (!n) return NULL;
    n->base.kind = MX_K_LEGELEM;
    if (name) n->name = mxUpperDup(name);
    if (value) n->value = mxDup(value);
    n->doc = (MxDoc*)ld;
    return n;
}

static MxLegColl* mxNewLegColl(MxNode* parent, int attrMode) {
    MxLegColl* c = (MxLegColl*)mxNewObj(MX_K_LEGCOLL, sizeof(MxLegColl));
    if (!c) return NULL;
    c->parent = parent;
    c->attrMode = attrMode;
    if (parent) mxAddRef((MxObj*)parent);
    return c;
}

static HRESULT mxInvokeLegDoc(MxLegDoc* ld, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    MxDoc* d = &ld->doc;
    MxNode* dn = (MxNode*)d;
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) {
        VARIANT* v = mxPutVal(dp);
        switch (dispid) {
        case 65641: { // url =
            wchar_t* ow = NULL; const wchar_t* s = mxArgStr(v, &ow);
            mxSetStr(&d->url, s ? s : L"");
            if (ow) free(ow);
            return S_OK;
        }
        case 65645: { // charset =
            wchar_t* ow = NULL; const wchar_t* s = mxArgStr(v, &ow);
            mxSetStr(&ld->charset, s ? s : L"");
            if (ow) free(ow);
            return S_OK;
        }
        case 65649: d->async = mxArgBool(v, 0) ? 1 : 0; return S_OK;
        default: return DISP_E_MEMBERNOTFOUND;
        }
    }
    switch (dispid) {
    case 65637: { // root
        MxNode* root = NULL;
        for (int i = 0; i < dn->nkids; i++)
            if (dn->kids[i] && dn->kids[i]->ntype == MX_N_ELEMENT) { root = dn->kids[i]; break; }
        mxSetObj(result, root ? (MxObj*)root : NULL);
        return S_OK;
    }
    case 65638: { // fileSize
        wchar_t buf[32];
        _snwprintf(buf, 31, L"%d", ld->legFileSize);
        buf[31] = 0;
        mxSetBstr(result, buf);
        return S_OK;
    }
    case 65639: mxSetBstr(result, ld->modDate ? ld->modDate : L""); return S_OK;
    case 65640: mxSetBstr(result, ld->updDate ? ld->updDate : L""); return S_OK;
    case 65641: mxSetBstr(result, d->url ? d->url : L""); return S_OK;
    case 65642: mxSetBstr(result, ld->mimeType ? ld->mimeType : L"text/xml"); return S_OK;
    case 65643: mxSetInt(result, ld->legReady); return S_OK;
    case 65644: { // createElement(vType, var1)
        VARIANT* a0 = mxArgAt(dp, 0);
        VARIANT* a1 = mxArgAt(dp, 1);
        wchar_t* ow1 = NULL;
        const wchar_t* nm = NULL;
        int vt = 0;
        if (a0 && a0->vt == VT_BSTR && a0->bstrVal) {
            nm = a0->bstrVal;
            vt = 0;
        } else {
            vt = mxArgLong(a0, 0);
            nm = mxArgStr(a1, &ow1);
        }
        if (vt == 3) { // document itself
            if (ow1) free(ow1);
            mxSetObj(result, (MxObj*)d);
            return S_OK;
        }
        int ntype = MX_N_ELEMENT;
        if (vt == 1) ntype = MX_N_TEXT;
        else if (vt == 2) ntype = MX_N_COMMENT;
        else if (vt == 4) ntype = MX_N_DOCTYPE;
        else if (vt == 5) ntype = MX_N_PI;
        else if (vt == 6) ntype = MX_N_FRAGMENT;
        MxNode* el = NULL;
        if (ntype == MX_N_ELEMENT || ntype == MX_N_DOCTYPE || ntype == MX_N_PI)
            el = mxLegNewNode(ld, ntype, nm ? nm : L"", (ntype == MX_N_PI) ? L"" : NULL);
        else
            el = mxLegNewNode(ld, ntype, NULL, nm ? nm : L"");
        if (el && ntype == MX_N_ELEMENT) {
            int hasRoot = 0;
            for (int i = 0; i < dn->nkids; i++)
                if (dn->kids[i] && dn->kids[i]->ntype == MX_N_ELEMENT) { hasRoot = 1; break; }
            if (!hasRoot) mxNodeAppend(dn, el);
        }
        if (ow1) free(ow1);
        mxSetObjTake(result, el ? (MxObj*)el : NULL);
        return S_OK;
    }
    case 65645: mxSetBstr(result, ld->charset ? ld->charset : L""); return S_OK;
    case 65646: mxSetBstr(result, L"1.0"); return S_OK;
    case 65647: mxSetBstr(result, ld->doctypeName ? ld->doctypeName : L""); return S_OK;
    case 65648: mxSetBstr(result, ld->dtdURL ? ld->dtdURL : L""); return S_OK;
    case 65649: mxSetBool(result, d->async ? -1 : 0); return S_OK;
    case 65650: { // load (C3 extension)
        int ok = mxDocLoadVariant(d, mxArgAt(dp, 0));
        if (ok) { mxLegMarkTree(dn); mxLegUpperTree(dn); ld->legReady = 4; }
        mxSetBool(result, ok ? -1 : 0);
        return S_OK;
    }
    case 65651: { // loadXML (C3 extension)
        wchar_t* ow = NULL; const wchar_t* s = mxArgStr(mxArgAt(dp, 0), &ow);
        int ok = 0;
        if (s) {
            ok = mxParseIntoDoc(d, s);
            if (ok) { mxLegMarkTree(dn); mxLegUpperTree(dn); ld->legReady = 4; }
        }
        if (ow) free(ow);
        mxSetBool(result, ok ? -1 : 0);
        return S_OK;
    }
    case 65653: { // GetErrorInfo (C3 adaptation: returns the native ParseError object)
        mxSetObj(result, (MxObj*)mxDocEnsureParseErr(d));
        return S_OK;
    }
    case 65652: { // xml (C3 extension)
        wchar_t* xml = mxSerializeAlloc(dn);
        mxSetBstrTake(result, SysAllocString(xml ? xml : L""));
        free(xml);
        return S_OK;
    }
    default: return DISP_E_MEMBERNOTFOUND;
    }
}

static HRESULT mxInvokeLegElem(MxNode* n, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) {
        VARIANT* v = mxPutVal(dp);
        switch (dispid) {
        case 65737: { // tagName =
            wchar_t* ow = NULL; const wchar_t* s = mxArgStr(v, &ow);
            if (s) {
                wchar_t* u = mxUpperDup(s);
                mxNodeSetName(n, u ? u : L"");
                free(u);
            }
            if (ow) free(ow);
            return S_OK;
        }
        case 65744: { // text =
            wchar_t* ow = NULL; const wchar_t* s = mxArgStr(v, &ow);
            if (n->ntype == MX_N_ELEMENT || n->ntype == MX_N_DOCUMENT || n->ntype == MX_N_FRAGMENT) {
                while (n->nkids > 0) {
                    MxNode* k = n->kids[n->nkids - 1];
                    if (!k) break;
                    mxNodeDetach(k);
                }
                if (s && s[0]) {
                    MxNode* t = mxNewNode(MX_N_TEXT);
                    if (t) {
                        t->base.kind = MX_K_LEGELEM;
                        t->value = mxDup(s);
                        t->doc = mxDocOfNode(n);
                        mxNodeAppend(n, t);
                        mxRelease((MxObj*)t);
                    }
                }
            } else {
                mxNodeSetValue(n, s ? s : L"");
            }
            if (ow) free(ow);
            return S_OK;
        }
        default: return DISP_E_MEMBERNOTFOUND;
        }
    }
    switch (dispid) {
    case 65737: mxSetBstr(result, n->name ? n->name : L""); return S_OK;
    case 65738: { // parent
        MxNode* p = n->parent;
        if (!p || p->ntype == MX_N_DOCUMENT) mxSetObj(result, NULL);
        else mxSetObj(result, (MxObj*)p);
        return S_OK;
    }
    case 65739: { // setAttribute(name, value)
        VARIANT* a0 = mxArgAt(dp, 0);
        VARIANT* a1 = mxArgAt(dp, 1);
        wchar_t* ow0 = NULL; wchar_t* ow1 = NULL;
        const wchar_t* nm = mxArgStr(a0, &ow0);
        const wchar_t* val = mxArgStr(a1, &ow1);
        if (nm && n->ntype == MX_N_ELEMENT) {
            wchar_t* u = mxUpperDup(nm);
            mxAttrSet(n, u ? u : nm, val ? val : L"", NULL);
            free(u);
        }
        if (ow0) free(ow0);
        if (ow1) free(ow1);
        mxSetEmpty(result);
        return S_OK;
    }
    case 65740: { // getAttribute(name)
        wchar_t* ow = NULL; const wchar_t* nm = mxArgStr(mxArgAt(dp, 0), &ow);
        MxNode* a = nm ? mxAttrFind(n, nm) : NULL;
        if (ow) free(ow);
        if (a) mxSetBstr(result, a->value ? a->value : L"");
        else mxSetEmpty(result);
        return S_OK;
    }
    case 65741: { // removeAttribute(name)
        wchar_t* ow = NULL; const wchar_t* nm = mxArgStr(mxArgAt(dp, 0), &ow);
        if (nm) mxAttrRemove(n, nm);
        if (ow) free(ow);
        mxSetEmpty(result);
        return S_OK;
    }
    case 65742: { // children
        if (n->nkids > 0) mxSetObjTake(result, (MxObj*)mxNewLegColl(n, 0));
        else mxSetObj(result, NULL);
        return S_OK;
    }
    case 65743: { // type (XMLELEM_TYPE)
        int t = 6;
        switch (n->ntype) {
        case MX_N_ELEMENT: t = 0; break;
        case MX_N_TEXT: t = 1; break;
        case MX_N_COMMENT: t = 2; break;
        case MX_N_DOCUMENT: t = 3; break;
        case MX_N_DOCTYPE: t = 4; break;
        case MX_N_PI: t = 5; break;
        default: t = 6; break;
        }
        mxSetInt(result, t);
        return S_OK;
    }
    case 65744: { // text
        if (n->ntype == MX_N_ELEMENT || n->ntype == MX_N_DOCUMENT || n->ntype == MX_N_FRAGMENT) {
            wchar_t* t = mxNodeTextAlloc(n);
            mxSetBstrTake(result, SysAllocString(t ? t : L""));
            free(t);
        } else {
            mxSetBstr(result, n->value ? n->value : L"");
        }
        return S_OK;
    }
    case 65745: { // addChild(child, lIndex?, lReserved?)
        void* o = mxArgObj(mxArgAt(dp, 0));
        if (!o) return S_OK;
        MxObj* co = (MxObj*)o;
        if (co->kind != MX_K_LEGELEM && co->kind != MX_K_NODE) return S_OK;
        MxNode* child = (MxNode*)co;
        VARIANT* a1 = mxArgAt(dp, 1);
        int idx = -1;
        if (a1 && !mxArgIsMissing(a1)) idx = mxArgLong(a1, -1);
        mxNodeInsert(n, child, idx < 0 ? n->nkids : idx);
        mxSetEmpty(result);
        return S_OK;
    }
    case 65746: { // removeChild(child)
        void* o = mxArgObj(mxArgAt(dp, 0));
        if (o) {
            MxNode* child = (MxNode*)o;
            if (child->parent == n) mxNodeDetach(child);
        }
        mxSetEmpty(result);
        return S_OK;
    }
    case 65747: { // attributes
        if (n->nattrs > 0) mxSetObjTake(result, (MxObj*)mxNewLegColl(n, 1));
        else mxSetObj(result, NULL);
        return S_OK;
    }
    default: return DISP_E_MEMBERNOTFOUND;
    }
}

static HRESULT mxInvokeLegColl(MxLegColl* c, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    MxNode* p = c->parent;
    if (!p) { mxSetObj(result, NULL); return S_OK; }
    int count = c->attrMode ? p->nattrs : p->nkids;
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) {
        VARIANT* v = mxPutVal(dp);
        if (dispid == 65537 && v) {
            int n = mxArgLong(v, 0);
            if (n < 0) n = 0;
            if (!c->attrMode) {
                while (p->nkids > n) {
                    MxNode* k = p->kids[p->nkids - 1];
                    if (!k) break;
                    mxNodeDetach(k);
                }
            } else {
                while (p->nattrs > n) {
                    MxNode* a = p->attrs[p->nattrs - 1];
                    if (!a) { p->nattrs--; continue; }
                    mxAttrRemove(p, a->name ? a->name : L"");
                }
            }
            return S_OK;
        }
        return DISP_E_MEMBERNOTFOUND;
    }
    switch (dispid) {
    case 65537: mxSetInt(result, count); return S_OK;
    case 65539: { // item(var1, var2)
        VARIANT* a0 = mxArgAt(dp, 0);
        VARIANT* a1 = mxArgAt(dp, 1);
        MxNode* hit = NULL;
        if (a0) {
            int numeric = 0;
            int idx = -1;
            VARTYPE avt = a0->vt;
            if (avt == VT_I4) { numeric = 1; idx = (int)a0->lVal; }
            else if (avt == VT_I2) { numeric = 1; idx = (int)a0->iVal; }
            else if (avt == VT_UI4) { numeric = 1; idx = (int)a0->ulVal; }
            else if (avt == VT_R8) { numeric = 1; idx = (int)a0->dblVal; }
            else if (avt == VT_BOOL) { numeric = 1; idx = a0->boolVal ? -1 : 0; }
            else if (avt == (VT_BYREF | VT_I4) && a0->plVal) { numeric = 1; idx = (int)*a0->plVal; }
            if (numeric) {
                if (idx >= 0 && idx < count) hit = c->attrMode ? p->attrs[idx] : p->kids[idx];
            } else {
                wchar_t* ow = NULL;
                const wchar_t* nm = mxArgStr(a0, &ow);
                if (!nm) nm = L"";
                int nth = 0;
                if (a1 && !mxArgIsMissing(a1)) nth = mxArgLong(a1, 0);
                if (nth < 0) nth = 0;
                int seen = 0;
                for (int i = 0; i < count; i++) {
                    MxNode* k = c->attrMode ? p->attrs[i] : p->kids[i];
                    if (!k || !k->name) continue;
                    if (mxEq(k->name, nm)) {
                        if (seen == nth) { hit = k; break; }
                        seen++;
                    }
                }
                if (ow) free(ow);
            }
        }
        if (!hit) { mxSetObj(result, NULL); return S_OK; }
        if (c->attrMode) {
            MxLegAttr* at = (MxLegAttr*)mxNewObj(MX_K_LEGATTR, sizeof(MxLegAttr));
            if (at) {
                at->name = mxDup(hit->name ? hit->name : L"");
                at->value = mxDup(hit->value ? hit->value : L"");
            }
            mxSetObjTake(result, (MxObj*)at);
        } else {
            mxSetObj(result, (MxObj*)hit);
        }
        return S_OK;
    }
    case -4: { // _newEnum / GetEnumerator
        MxEnum* e = mxEnumNew(count);
        if (!e) return E_OUTOFMEMORY;
        for (int i = 0; i < count; i++) {
            MxNode* it = c->attrMode ? p->attrs[i] : p->kids[i];
            if (c->attrMode) {
                MxLegAttr* at = (MxLegAttr*)mxNewObj(MX_K_LEGATTR, sizeof(MxLegAttr));
                if (at) {
                    at->name = mxDup(it && it->name ? it->name : L"");
                    at->value = mxDup(it && it->value ? it->value : L"");
                }
                e->items[i].vt = VT_DISPATCH;
                e->items[i].pdispVal = (IDispatch*)at;
            } else {
                e->items[i].vt = VT_DISPATCH;
                e->items[i].pdispVal = (IDispatch*)it;
                if (it) mxAddRef((MxObj*)it);
            }
        }
        mxSetEnumResult(result, (IEnumVARIANT*)e);
        return S_OK;
    }
    default: return DISP_E_MEMBERNOTFOUND;
    }
}

static HRESULT mxInvokeLegAttr(MxLegAttr* a, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    (void)flags; (void)dp;
    switch (dispid) {
    case 65937: mxSetBstr(result, a->name ? a->name : L""); return S_OK;
    case 65938: mxSetBstr(result, a->value ? a->value : L""); return S_OK;
    default: return DISP_E_MEMBERNOTFOUND;
    }
}

// ---- MXNamespaceManager ----------------------------------------------------

static MxNsMgr* mxNewNsMgr(void) {
    MxNsMgr* m = (MxNsMgr*)mxNewObj(MX_K_NSMGR, sizeof(MxNsMgr));
    if (!m) return NULL;
    m->allowOverride = 1;
    m->depth = 1;
    return m;
}

static void mxNsFrameClear(MxNsFrame* f) {
    if (!f) return;
    for (int i = 0; i < f->count; i++) {
        free(f->entries[i].prefix);
        free(f->entries[i].uri);
    }
    f->count = 0;
}

static void mxNsFrameSet(MxNsFrame* f, const wchar_t* prefix, const wchar_t* uri) {
    if (!f) return;
    if (!prefix) prefix = L"";
    if (!uri) uri = L"";
    for (int i = 0; i < f->count; i++) {
        if (mxNsPrefixEq(f->entries[i].prefix, prefix)) {
            mxSetStr(&f->entries[i].uri, uri);
            return;
        }
    }
    if (f->count >= f->cap) {
        int nc = f->cap ? f->cap * 2 : 8;
        MxNsEntry* ne = (MxNsEntry*)realloc(f->entries, (size_t)nc * sizeof(MxNsEntry));
        if (!ne) return;
        f->entries = ne;
        f->cap = nc;
    }
    f->entries[f->count].prefix = mxDup(prefix);
    f->entries[f->count].uri = mxDup(uri);
    f->count++;
}

static const wchar_t* mxNsMgrLookup(MxNsMgr* m, const wchar_t* prefix) {
    if (!prefix) prefix = L"";
    for (int i = m->depth - 1; i >= 0; i--) {
        MxNsFrame* f = &m->frames[i];
        for (int j = f->count - 1; j >= 0; j--) {
            if (mxNsPrefixEq(f->entries[j].prefix, prefix)) return f->entries[j].uri ? f->entries[j].uri : L"";
        }
    }
    if (mxNsPrefixEq(prefix, L"xml")) return L"http://www.w3.org/XML/1998/namespace";
    return NULL;
}

static const wchar_t* mxNsLookupNode(MxNode* node, const wchar_t* prefix) {
    if (!prefix) prefix = L"";
    if (!node) return NULL;
    if (node->ntype == MX_N_ATTR && node->attrOwner) node = node->attrOwner;
    for (MxNode* cur = node; cur; cur = cur->parent) {
        if (cur->ntype != MX_N_ELEMENT) continue;
        for (int i = 0; i < cur->nattrs; i++) {
            MxNode* a = cur->attrs[i];
            if (!a || !a->name) continue;
            if (prefix[0] == 0) {
                if (_wcsicmp(a->name, L"xmlns") == 0) return a->value ? a->value : L"";
            } else if (_wcsnicmp(a->name, L"xmlns:", 6) == 0 && mxNsPrefixEq(a->name + 6, prefix)) {
                return a->value ? a->value : L"";
            }
        }
    }
    if (mxNsPrefixEq(prefix, L"xml")) return L"http://www.w3.org/XML/1998/namespace";
    return NULL;
}

static MxNsPrefix* mxNsPrefixNew(int cap) {
    MxNsPrefix* p = (MxNsPrefix*)mxNewObj(MX_K_NSPREFIX, sizeof(MxNsPrefix));
    if (!p) return NULL;
    if (cap > 0) p->items = (wchar_t**)calloc((size_t)cap, sizeof(wchar_t*));
    return p;
}

static void mxNsPrefixAdd(MxNsPrefix* p, const wchar_t* s) {
    if (!p) return;
    for (int i = 0; i < p->count; i++) if (mxNsPrefixEq(p->items[i], s)) return;
    wchar_t** ni = (wchar_t**)realloc(p->items, (size_t)(p->count + 1) * sizeof(wchar_t*));
    if (!ni) return;
    p->items = ni;
    p->items[p->count++] = mxDup(s ? s : L"");
}

static MxNsPrefix* mxNsCollectDeclared(MxNsMgr* m) {
    MxNsPrefix* p = mxNsPrefixNew(8);
    if (!p) return NULL;
    for (int i = 0; i < m->depth; i++) {
        MxNsFrame* f = &m->frames[i];
        for (int j = 0; j < f->count; j++) mxNsPrefixAdd(p, f->entries[j].prefix ? f->entries[j].prefix : L"");
    }
    mxNsPrefixAdd(p, L"xml");
    return p;
}

static MxNsPrefix* mxNsCollectForUri(MxNsMgr* m, const wchar_t* uri) {
    MxNsPrefix* p = mxNsPrefixNew(8);
    if (!p) return NULL;
    if (!uri) uri = L"";
    MxNsPrefix* all = mxNsCollectDeclared(m);
    if (all) {
        for (int i = 0; i < all->count; i++) {
            const wchar_t* pre = all->items[i];
            const wchar_t* u = mxNsMgrLookup(m, pre);
            if (u && wcscmp(u, uri) == 0) mxNsPrefixAdd(p, pre);
        }
        mxRelease((MxObj*)all);
    }
    return p;
}

static HRESULT mxInvokeNsMgr(MxNsMgr* m, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) {
        VARIANT* v = mxPutVal(dp);
        if (dispid == 1406 || dispid == -1001) { m->allowOverride = mxArgBool(v, 1) ? 1 : 0; return S_OK; }
        return DISP_E_MEMBERNOTFOUND;
    }
    switch (dispid) {
    case 1406: case -1002: // allowOverride / getAllowOverride
        mxSetBool(result, m->allowOverride ? -1 : 0);
        return S_OK;
    case 1407: { // reset
        for (int i = 0; i < m->depth; i++) mxNsFrameClear(&m->frames[i]);
        m->depth = 1;
        mxSetEmpty(result);
        return S_OK;
    }
    case 1408: { // pushContext
        if (m->depth < MX_NS_MAX_DEPTH) {
            mxNsFrameClear(&m->frames[m->depth]);
            m->depth++;
        }
        mxSetEmpty(result);
        return S_OK;
    }
    case 1409: { // pushNodeContext(contextNode, fDeep=True)
        VARIANT* a0 = mxArgAt(dp, 0);
        VARIANT* a1 = mxArgAt(dp, 1);
        int deep = 1;
        if (a1 && !mxArgIsMissing(a1)) deep = mxArgBool(a1, 1) ? 1 : 0;
        MxNode* node = (MxNode*)mxArgObj(a0);
        if (m->depth >= MX_NS_MAX_DEPTH) { mxSetEmpty(result); return S_OK; }
        mxNsFrameClear(&m->frames[m->depth]);
        MxNsFrame* f = &m->frames[m->depth];
        m->depth++;
        if (node) {
            if (node->ntype == MX_N_ATTR && node->attrOwner) node = node->attrOwner;
            MxNode* chain[128];
            int nc = 0;
            for (MxNode* cur = node; cur && nc < 128; cur = cur->parent) {
                if (cur->ntype == MX_N_ELEMENT) chain[nc++] = cur;
                if (!deep) break;
            }
            for (int ci = nc - 1; ci >= 0; ci--) {
                MxNode* el = chain[ci];
                for (int i = 0; i < el->nattrs; i++) {
                    MxNode* a = el->attrs[i];
                    if (!a || !a->name) continue;
                    if (_wcsicmp(a->name, L"xmlns") == 0) mxNsFrameSet(f, L"", a->value ? a->value : L"");
                    else if (_wcsnicmp(a->name, L"xmlns:", 6) == 0) mxNsFrameSet(f, a->name + 6, a->value ? a->value : L"");
                }
            }
        }
        mxSetEmpty(result);
        return S_OK;
    }
    case 1410: { // popContext
        if (m->depth > 1) {
            m->depth--;
            mxNsFrameClear(&m->frames[m->depth]);
        }
        mxSetEmpty(result);
        return S_OK;
    }
    case 1411: { // declarePrefix(prefix, namespaceURI)
        VARIANT* a0 = mxArgAt(dp, 0);
        VARIANT* a1 = mxArgAt(dp, 1);
        wchar_t* ow0 = NULL; wchar_t* ow1 = NULL;
        const wchar_t* pre = mxArgStr(a0, &ow0);
        const wchar_t* uri = mxArgStr(a1, &ow1);
        if (!pre) pre = L"";
        if (!uri) uri = L"";
        if (m->depth <= 1 && !m->allowOverride) {
            if (ow0) free(ow0);
            if (ow1) free(ow1);
            return E_INVALIDARG;
        }
        MxNsFrame* f = &m->frames[m->depth - 1];
        if (!m->allowOverride) {
            for (int i = 0; i < f->count; i++) {
                if (mxNsPrefixEq(f->entries[i].prefix, pre) && !mxNsPrefixEq(f->entries[i].uri, uri)) {
                    if (ow0) free(ow0);
                    if (ow1) free(ow1);
                    return E_FAIL;
                }
            }
        }
        mxNsFrameSet(f, pre, uri);
        if (ow0) free(ow0);
        if (ow1) free(ow1);
        mxSetEmpty(result);
        return S_OK;
    }
    case 1412: { // getDeclaredPrefixes
        MxNsPrefix* p = mxNsCollectDeclared(m);
        mxSetObjTake(result, (MxObj*)p);
        return S_OK;
    }
    case 1413: { // getPrefixes(namespaceURI)
        wchar_t* ow = NULL; const wchar_t* uri = mxArgStr(mxArgAt(dp, 0), &ow);
        MxNsPrefix* p = mxNsCollectForUri(m, uri ? uri : L"");
        if (ow) free(ow);
        mxSetObjTake(result, (MxObj*)p);
        return S_OK;
    }
    case 1414: { // getURI(prefix) or IMX getURI(prefix, contextNode, ...)
        int nargs = dp ? (int)dp->cArgs : 0;
        wchar_t* ow = NULL; const wchar_t* pre = mxArgStr(mxArgAt(dp, 0), &ow);
        if (!pre) pre = L"";
        const wchar_t* uri = NULL;
        if (nargs >= 2) {
            MxNode* node = (MxNode*)mxArgObj(mxArgAt(dp, 1));
            uri = mxNsLookupNode(node, pre);
            if (nargs >= 4) {
                VARIANT* outBuf = mxArgAt(dp, 2);
                VARIANT* outLen = mxArgAt(dp, 3);
                if (uri && outBuf && outBuf->vt == (VT_BYREF | VT_BSTR) && outBuf->pbstrVal) {
                    SysFreeString(*outBuf->pbstrVal);
                    *outBuf->pbstrVal = SysAllocString(uri);
                }
                if (outLen && outLen->vt == (VT_BYREF | VT_I4) && outLen->plVal)
                    *outLen->plVal = uri ? (int)wcslen(uri) : 0;
            }
        } else {
            uri = mxNsMgrLookup(m, pre);
        }
        if (ow) free(ow);
        if (uri) mxSetBstr(result, uri);
        else mxSetNull(result);
        return S_OK;
    }
    case 1415: { // getURIFromNode(strPrefix, contextNode)
        wchar_t* ow = NULL; const wchar_t* pre = mxArgStr(mxArgAt(dp, 0), &ow);
        MxNode* node = (MxNode*)mxArgObj(mxArgAt(dp, 1));
        if (!pre) pre = L"";
        const wchar_t* uri = mxNsLookupNode(node, pre);
        if (ow) free(ow);
        if (uri) mxSetBstr(result, uri);
        else mxSetNull(result);
        return S_OK;
    }
    case -1003: { // IMXNamespaceManager::getDeclaredPrefix(nIndex)
        int idx = mxArgLong(mxArgAt(dp, 0), -1);
        MxNsPrefix* p = mxNsCollectDeclared(m);
        if (p && idx >= 0 && idx < p->count) mxSetBstr(result, p->items[idx] ? p->items[idx] : L"");
        else mxSetEmpty(result);
        if (p) mxRelease((MxObj*)p);
        return S_OK;
    }
    case -1004: { // IMXNamespaceManager::getPrefix(pwszNamespaceURI, nIndex)
        wchar_t* ow = NULL; const wchar_t* uri = mxArgStr(mxArgAt(dp, 0), &ow);
        int idx = mxArgLong(mxArgAt(dp, 1), -1);
        MxNsPrefix* p = mxNsCollectForUri(m, uri ? uri : L"");
        if (p && idx >= 0 && idx < p->count) mxSetBstr(result, p->items[idx] ? p->items[idx] : L"");
        else mxSetEmpty(result);
        if (p) mxRelease((MxObj*)p);
        if (ow) free(ow);
        return S_OK;
    }
    default: return DISP_E_MEMBERNOTFOUND;
    }
}

static HRESULT mxInvokeNsPrefix(MxNsPrefix* p, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    (void)flags;
    switch (dispid) {
    case 0: { // item(index) -- default property
        int idx = mxArgLong(mxArgAt(dp, 0), -1);
        if (idx >= 0 && idx < p->count) mxSetBstr(result, p->items[idx] ? p->items[idx] : L"");
        else mxSetNull(result);
        return S_OK;
    }
    case 1416: mxSetInt(result, p->count); return S_OK;
    case -4: {
        MxEnum* e = mxEnumNew(p->count);
        if (!e) return E_OUTOFMEMORY;
        for (int i = 0; i < p->count; i++) {
            e->items[i].vt = VT_BSTR;
            e->items[i].bstrVal = SysAllocString(p->items[i] ? p->items[i] : L"");
        }
        mxSetEnumResult(result, (IEnumVARIANT*)e);
        return S_OK;
    }
    default: return DISP_E_MEMBERNOTFOUND;
    }
}

// ---- DSOControl (b969) ----------------------------------------------------

static MxDso* mxNewDso(void) {
    MxDso* s = (MxDso*)mxNewObj(MX_K_DSO, sizeof(MxDso));
    return s;
}

static HRESULT mxInvokeDso(MxDso* s, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) {
        VARIANT* v = mxPutVal(dp);
        switch (dispid) {
        case 65537: { // XMLDocument =
            void* o = mxArgObj(v);
            if (o && (((MxObj*)o)->kind == MX_K_DOC || ((MxObj*)o)->kind == MX_K_LEGDOC)) {
                MxObj* no = (MxObj*)o;
                mxAddRef(no);
                if (s->xmlDoc) mxRelease(s->xmlDoc);
                s->xmlDoc = no;
            } else if (!o) {
                if (s->xmlDoc) { mxRelease(s->xmlDoc); s->xmlDoc = NULL; }
            }
            return S_OK;
        }
        case 65538: s->javaCompatible = mxArgBool(v, 0) ? 1 : 0; return S_OK;
        default: return DISP_E_MEMBERNOTFOUND;
        }
    }
    switch (dispid) {
    case 65537: mxSetObj(result, s->xmlDoc); return S_OK;
    case 65538: mxSetBool(result, s->javaCompatible ? -1 : 0); return S_OK;
    case -525: { // readyState
        int rs = 0;
        if (s->xmlDoc && s->xmlDoc->kind == MX_K_DOC) rs = ((MxDoc*)s->xmlDoc)->readyState;
        mxSetInt(result, rs);
        return S_OK;
    }
    default: return DISP_E_MEMBERNOTFOUND;
    }
}

// ---- b969: res:// URL support --------------------------------------------

// res://C://dir//f.xml or res:///C:/dir/f.xml -> local filesystem path
static int mxResToPath(const wchar_t* url, wchar_t* out, int cap) {
    if (!url || !out || cap < 4) return 0;
    if (_wcsnicmp(url, L"res://", 6) != 0) return 0;
    const wchar_t* p = url + 6;
    while (*p == L'/' || *p == L'\\') p++;
    if (!*p) return 0;
    int k = 0;
    while (*p && k < cap - 1) {
        wchar_t c = *p++;
        if (c == L'/') c = L'\\';
        out[k++] = c;
    }
    out[k] = 0;
    return k > 0;
}

static unsigned char* mxReadFileBytesAlloc(const wchar_t* path, DWORD* outLen) {
    if (outLen) *outLen = 0;
    HANDLE h = CreateFileW(path, GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE, NULL,
                           OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, NULL);
    if (h == INVALID_HANDLE_VALUE) return NULL;
    DWORD sz = GetFileSize(h, NULL);
    if (sz == INVALID_FILE_SIZE || sz > 64 * 1024 * 1024) { CloseHandle(h); return NULL; }
    unsigned char* buf = (unsigned char*)malloc((size_t)sz + 1);
    if (!buf) { CloseHandle(h); return NULL; }
    DWORD got = 0;
    BOOL ok = ReadFile(h, buf, sz, &got, NULL);
    CloseHandle(h);
    if (!ok) { free(buf); return NULL; }
    buf[got] = 0;
    if (outLen) *outLen = got;
    return buf;
}


// ---- b970: native SAX (SAXXMLReader / SAXAttributes / IVBSAXLocator) ---------

static MxSaxAttrs* mxNewSaxAttrs(void) {
    return (MxSaxAttrs*)mxNewObj(MX_K_SAXATTRS, sizeof(MxSaxAttrs));
}

static void mxSaxAttrAdd(MxSaxAttrs* a, const wchar_t* uri, const wchar_t* local,
                         const wchar_t* qname, const wchar_t* type, const wchar_t* value) {
    if (!a) return;
    if (a->count >= a->cap) {
        int nc = a->cap ? a->cap * 2 : 8;
        MxSaxAttr* ni = (MxSaxAttr*)realloc(a->items, (size_t)nc * sizeof(MxSaxAttr));
        if (!ni) return;
        a->items = ni; a->cap = nc;
    }
    MxSaxAttr* it = &a->items[a->count];
    memset(it, 0, sizeof(*it));
    it->uri = mxDup(uri ? uri : L"");
    it->local = mxDup(local ? local : L"");
    it->qname = mxDup(qname ? qname : L"");
    it->type = mxDup(type ? type : L"CDATA");
    it->value = mxDup(value ? value : L"");
    a->count++;
}

static MxSaxLoc* mxNewSaxLoc(void) {
    MxSaxLoc* l = (MxSaxLoc*)mxNewObj(MX_K_SAXLOC, sizeof(MxSaxLoc));
    if (!l) return NULL;
    l->publicId = mxDup(L"");
    l->systemId = mxDup(L"");
    return l;
}

static MxSaxReader* mxNewSaxReader(void) {
    MxSaxReader* r = (MxSaxReader*)mxNewObj(MX_K_SAXREADER, sizeof(MxSaxReader));
    if (!r) return NULL;
    r->baseURL = mxDup(L"");
    r->secureBaseURL = mxDup(L"");
    return r;
}

// 外部 IDispatch*（非 MxObj，如 C3 类 COM 包装器）→ VARIANT：必须走 IUnknown::AddRef，
// 不能走 mxSetObj/mxAddRef（那是 MxObj 布局的 ref 字段，会把包装器 vtable/refCount 读错位）。
static void mxSetExtObj(VARIANT* r, void* o) {
    if (!r) return;
    VariantInit(r);
    if (!o) { r->vt = VT_DISPATCH; r->pdispVal = NULL; return; }
    IUnknown* u = (IUnknown*)o;
    u->lpVtbl->AddRef(u);
    r->vt = VT_DISPATCH;
    r->pdispVal = (IDispatch*)o;
}

static void mxSaxSetHandler(void** slot, void* obj) {
    if (*slot) { IUnknown* u = (IUnknown*)*slot; *slot = NULL; u->lpVtbl->Release(u); }
    if (obj) { IUnknown* u = (IUnknown*)obj; u->lpVtbl->AddRef(u); *slot = obj; }
}

// b972: real DISPID -> member name map for SAX callback interfaces (IVBSAX* / ISAX*).
static const wchar_t* mxSaxCbName(int dispid) {
    switch (dispid) {
    case 1319: return L"resolveEntity";
    case 1322: return L"documentLocator";
    case 1323: return L"startDocument";
    case 1324: return L"endDocument";
    case 1325: return L"startPrefixMapping";
    case 1326: return L"endPrefixMapping";
    case 1327: return L"startElement";
    case 1328: return L"endElement";
    case 1329: return L"characters";
    case 1330: return L"ignorableWhitespace";
    case 1331: return L"processingInstruction";
    case 1332: return L"skippedEntity";
    case 1334: return L"putDocumentLocator";
    case 1335: return L"notationDecl";
    case 1336: return L"unparsedEntityDecl";
    case 1339: return L"error";
    case 1340: return L"fatalError";
    case 1341: return L"ignorableWarning";
    case 1358: return L"startDTD";
    case 1359: return L"endDTD";
    case 1360: return L"startEntity";
    case 1361: return L"endEntity";
    case 1362: return L"startCDATA";
    case 1363: return L"endCDATA";
    case 1364: return L"comment";
    case 1367: return L"elementDecl";
    case 1368: return L"attributeDecl";
    case 1369: return L"internalEntityDecl";
    case 1370: return L"externalEntityDecl";
    default: return NULL;
    }
}

// Invoke a SAX handler member: real DISPID first, name fallback for generic IDispatch sinks.
static int mxSaxInvoke(void* handler, int dispid, const wchar_t* name, int argc, VARIANT* args, VARIANT* out) {
    if (out) VariantInit(out);
    if (!handler) return 0;
    if (!name) name = mxSaxCbName(dispid);
    IDispatch* d = (IDispatch*)handler;
    VARIANT res; VariantInit(&res);
    DISPPARAMS dp; memset(&dp, 0, sizeof(dp));
    VARIANT* rg = NULL;
    if (argc > 0 && args) {
        rg = (VARIANT*)calloc((size_t)argc, sizeof(VARIANT));
        if (!rg) return 0;
        for (int i = 0; i < argc; i++) rg[argc - 1 - i] = args[i];
        dp.rgvarg = rg;
        dp.cArgs = (UINT)argc;
    }
    HRESULT hr = d->lpVtbl->Invoke(d, (DISPID)dispid, &IID_NULL, LOCALE_USER_DEFAULT,
                                   DISPATCH_METHOD | DISPATCH_PROPERTYGET, &dp, &res, NULL, NULL);
    if (FAILED(hr) && name) {
        DISPID did = 0;
        OLECHAR* nm = (OLECHAR*)name;
        if (SUCCEEDED(d->lpVtbl->GetIDsOfNames(d, &IID_NULL, &nm, 1, LOCALE_USER_DEFAULT, &did))) {
            VariantClear(&res);
            hr = d->lpVtbl->Invoke(d, did, &IID_NULL, LOCALE_USER_DEFAULT,
                                   DISPATCH_METHOD | DISPATCH_PROPERTYGET, &dp, &res, NULL, NULL);
        }
    }
    if (rg) free(rg);
    if (out) { *out = res; }
    else VariantClear(&res);
    return SUCCEEDED(hr) ? 1 : 0;
}

static void mxSaxClearArgs(VARIANT* a, int n) {
    for (int i = 0; i < n; i++) VariantClear(&a[i]);
}

static void mxSaxStartElement(MxSaxReader* r, MxNode* el) {
    if (!r || !el || !r->contentHandler) return;
    MxSaxAttrs* attrs = mxNewSaxAttrs();
    if (attrs && el->attrs) {
        for (int i = 0; i < el->nattrs; i++) {
            MxNode* a = el->attrs[i];
            if (!a || !a->name) continue;
            if (_wcsnicmp(a->name, L"xmlns", 5) == 0) continue;  // namespace decls are not attributes
            const wchar_t* uri = a->nsuri ? a->nsuri : L"";
            mxSaxAttrAdd(attrs, uri, mxLocalName(a->name), a->name, L"CDATA", a->value ? a->value : L"");
        }
    }
    VARIANT args[4];
    VariantInit(&args[0]); VariantInit(&args[1]); VariantInit(&args[2]); VariantInit(&args[3]);
    mxSetBstr(&args[0], el->nsuri ? el->nsuri : L"");
    mxSetBstr(&args[1], mxLocalName(el->name ? el->name : L""));
    mxSetBstr(&args[2], el->name ? el->name : L"");
    args[3].vt = VT_DISPATCH;
    args[3].pdispVal = attrs ? (IDispatch*)attrs : NULL;
    mxSaxInvoke(r->contentHandler, 1327, L"startElement", 4, args, NULL);
    mxSaxClearArgs(args, 4);
}

static void mxSaxEndElement(MxSaxReader* r, MxNode* el) {
    if (!r || !el || !r->contentHandler) return;
    VARIANT args[3];
    VariantInit(&args[0]); VariantInit(&args[1]); VariantInit(&args[2]);
    mxSetBstr(&args[0], el->nsuri ? el->nsuri : L"");
    mxSetBstr(&args[1], mxLocalName(el->name ? el->name : L""));
    mxSetBstr(&args[2], el->name ? el->name : L"");
    mxSaxInvoke(r->contentHandler, 1328, L"endElement", 3, args, NULL);
    mxSaxClearArgs(args, 3);
}

static void mxSaxCharacters(MxSaxReader* r, const wchar_t* text) {
    if (!r || !r->contentHandler || !text || !text[0]) return;
    VARIANT args[1];
    VariantInit(&args[0]);
    mxSetBstr(&args[0], text);
    mxSaxInvoke(r->contentHandler, 1329, L"characters", 1, args, NULL);
    mxSaxClearArgs(args, 1);
}

static void mxSaxPI(MxSaxReader* r, const wchar_t* target, const wchar_t* data) {
    if (!r || !r->contentHandler) return;
    VARIANT args[2];
    VariantInit(&args[0]); VariantInit(&args[1]);
    mxSetBstr(&args[0], target ? target : L"");
    mxSetBstr(&args[1], data ? data : L"");
    mxSaxInvoke(r->contentHandler, 1331, L"processingInstruction", 2, args, NULL);
    mxSaxClearArgs(args, 2);
}

// b972: property-put invoke (documentLocator delivery on IVBSAXContentHandler).
static int mxSaxInvokePut(void* handler, int dispid, const wchar_t* name, VARIANT* val) {
    if (!handler) return 0;
    IDispatch* d = (IDispatch*)handler;
    VARIANT res;
    VariantInit(&res);
    DISPPARAMS dp;
    memset(&dp, 0, sizeof(dp));
    VARIANT rg;
    rg = *val;
    dp.rgvarg = &rg;
    dp.cArgs = 1;
    HRESULT hr = d->lpVtbl->Invoke(d, (DISPID)dispid, &IID_NULL, LOCALE_USER_DEFAULT,
                                   DISPATCH_PROPERTYPUT, &dp, &res, NULL, NULL);
    if (FAILED(hr) && name) {
        DISPID did = 0;
        OLECHAR* nm = (OLECHAR*)name;
        if (SUCCEEDED(d->lpVtbl->GetIDsOfNames(d, &IID_NULL, &nm, 1, LOCALE_USER_DEFAULT, &did))) {
            VariantClear(&res);
            hr = d->lpVtbl->Invoke(d, did, &IID_NULL, LOCALE_USER_DEFAULT,
                                   DISPATCH_PROPERTYPUT, &dp, &res, NULL, NULL);
        }
    }
    VariantClear(&res);
    return SUCCEEDED(hr) ? 1 : 0;
}

static void mxSaxNotify(MxSaxReader* r, void* handler, int dispid, int argc, VARIANT* args) {
    (void)r;
    if (!handler) return;
    mxSaxInvoke(handler, dispid, NULL, argc, args, NULL);
}

// b972: minimal DTD internal-subset scanner -> lexical/decl/dtd/entityResolver callbacks.
static const wchar_t* mxSaxSkipWs(const wchar_t* p) {
    if (!p) return L"";
    while (*p == L' ' || *p == L'\t' || *p == L'\r' || *p == L'\n') p++;
    return p;
}
static const wchar_t* mxSaxReadQuoted(const wchar_t* p, wchar_t* out, int cap) {
    if (out && cap > 0) out[0] = 0;
    if (!p || (*p != L'"' && *p != L'\'')) return p;
    wchar_t q = *p++;
    int n = 0;
    while (*p && *p != q) {
        if (out && n < cap - 1) out[n++] = *p;
        p++;
    }
    if (out && cap > 0) out[n] = 0;
    if (*p == q) p++;
    return p;
}
static const wchar_t* mxSaxReadToken(const wchar_t* p, wchar_t* out, int cap) {
    p = mxSaxSkipWs(p);
    int n = 0;
    while (*p && *p != L' ' && *p != L'\t' && *p != L'\r' && *p != L'\n' &&
           *p != L'<' && *p != L'>' && *p != L'[' && *p != L']' &&
           *p != L'(' && *p != L')' && *p != L'"' && *p != L'\'') {
        if (out && n < cap - 1) out[n++] = *p;
        p++;
    }
    if (out && cap > 0) out[n] = 0;
    return p;
}
static const wchar_t* mxSaxReadParen(const wchar_t* p, wchar_t* out, int cap) {
    p = mxSaxSkipWs(p);
    if (*p != L'(') return mxSaxReadToken(p, out, cap);
    int n = 0;
    while (*p && *p != L')') {
        if (out && n < cap - 1) out[n++] = *p;
        p++;
    }
    if (*p == L')') {
        if (out && n < cap - 1) out[n++] = *p;
        p++;
    }
    if (out && cap > 0) out[n] = 0;
    return p;
}

static void mxSaxDoctype(MxSaxReader* r, MxNode* dt) {
    if (!r || !dt) return;
    wchar_t pub[256];
    wchar_t sys[256];
    pub[0] = 0;
    sys[0] = 0;
    const wchar_t* p = mxSaxSkipWs(dt->value ? dt->value : L"");
    if (_wcsnicmp(p, L"PUBLIC", 6) == 0) {
        p += 6;
        p = mxSaxSkipWs(p);
        p = mxSaxReadQuoted(p, pub, 256);
        p = mxSaxSkipWs(p);
        p = mxSaxReadQuoted(p, sys, 256);
    } else if (_wcsnicmp(p, L"SYSTEM", 6) == 0) {
        p += 6;
        p = mxSaxSkipWs(p);
        p = mxSaxReadQuoted(p, sys, 256);
    }
    {
        VARIANT a[3];
        VariantInit(&a[0]);
        VariantInit(&a[1]);
        VariantInit(&a[2]);
        mxSetBstr(&a[0], dt->name ? dt->name : L"");
        mxSetBstr(&a[1], pub);
        mxSetBstr(&a[2], sys);
        mxSaxNotify(r, r->lexicalHandler, 1358, 3, a);
        mxSaxClearArgs(a, 3);
    }
    if (r->entityResolver && (pub[0] || sys[0])) {
        VARIANT a[2];
        VariantInit(&a[0]);
        VariantInit(&a[1]);
        mxSetBstr(&a[0], pub);
        mxSetBstr(&a[1], sys);
        mxSaxInvoke(r->entityResolver, 1319, NULL, 2, a, NULL);
        mxSaxClearArgs(a, 2);
    }
    p = mxSaxSkipWs(p);
    if (*p == L'[') {
        p++;
        while (p && *p) {
            p = mxSaxSkipWs(p);
            if (!*p || *p == L']') break;
            if (p[0] == L'<' && p[1] == L'!') {
                p += 2;
                wchar_t kw[32];
                p = mxSaxReadToken(p, kw, 32);
                if (_wcsicmp(kw, L"ELEMENT") == 0) {
                    wchar_t nm[128];
                    p = mxSaxReadToken(p, nm, 128);
                    const wchar_t* ms = mxSaxSkipWs(p);
                    wchar_t model[256];
                    int mn = 0;
                    const wchar_t* q = ms;
                    while (*q && *q != L'>') {
                        if (mn < 255) model[mn++] = *q;
                        q++;
                    }
                    model[mn] = 0;
                    while (mn > 0 && (model[mn - 1] == L' ' || model[mn - 1] == L'\t' ||
                                      model[mn - 1] == L'\r' || model[mn - 1] == L'\n')) model[--mn] = 0;
                    p = (*q == L'>') ? q + 1 : q;
                    VARIANT a[2];
                    VariantInit(&a[0]);
                    VariantInit(&a[1]);
                    mxSetBstr(&a[0], nm);
                    mxSetBstr(&a[1], model);
                    mxSaxNotify(r, r->declHandler, 1367, 2, a);
                    mxSaxClearArgs(a, 2);
                } else if (_wcsicmp(kw, L"ATTLIST") == 0) {
                    wchar_t elem[128];
                    p = mxSaxReadToken(p, elem, 128);
                    while (p && *p) {
                        p = mxSaxSkipWs(p);
                        if (!*p || *p == L'>' || *p == L']') break;
                        wchar_t attr[128];
                        p = mxSaxReadToken(p, attr, 128);
                        if (!attr[0]) { p++; continue; }
                        wchar_t type[128];
                        p = mxSaxReadParen(p, type, 128);
                        p = mxSaxSkipWs(p);
                        wchar_t deft[64];
                        wchar_t val[128];
                        deft[0] = 0;
                        val[0] = 0;
                        if (*p == L'#') {
                            p = mxSaxReadToken(p, deft, 64);
                            if (_wcsicmp(deft, L"#FIXED") == 0) {
                                p = mxSaxSkipWs(p);
                                p = mxSaxReadQuoted(p, val, 128);
                            }
                        } else if (*p == L'"' || *p == L'\'') {
                            wcscpy(deft, L"#DEFAULT");
                            p = mxSaxReadQuoted(p, val, 128);
                        } else {
                            p = mxSaxReadQuoted(p, val, 128);
                        }
                        VARIANT a[5];
                        for (int i = 0; i < 5; i++) VariantInit(&a[i]);
                        mxSetBstr(&a[0], elem);
                        mxSetBstr(&a[1], attr);
                        mxSetBstr(&a[2], type);
                        mxSetBstr(&a[3], deft);
                        mxSetBstr(&a[4], val);
                        mxSaxNotify(r, r->declHandler, 1368, 5, a);
                        mxSaxClearArgs(a, 5);
                    }
                    if (*p == L'>') p++;
                } else if (_wcsicmp(kw, L"ENTITY") == 0) {
                    wchar_t nm[128];
                    p = mxSaxReadToken(p, nm, 128);
                    p = mxSaxSkipWs(p);
                    if (*p == L'"' || *p == L'\'') {
                        wchar_t val[512];
                        p = mxSaxReadQuoted(p, val, 512);
                        VARIANT a[2];
                        VariantInit(&a[0]);
                        VariantInit(&a[1]);
                        mxSetBstr(&a[0], nm);
                        mxSetBstr(&a[1], val);
                        mxSaxNotify(r, r->declHandler, 1369, 2, a);
                        mxSaxClearArgs(a, 2);
                        p = mxSaxSkipWs(p);
                        if (*p == L'>') p++;
                    } else {
                        wchar_t epub[128];
                        wchar_t esys[128];
                        wchar_t notation[128];
                        epub[0] = 0;
                        esys[0] = 0;
                        notation[0] = 0;
                        if (_wcsnicmp(p, L"PUBLIC", 6) == 0) {
                            p += 6;
                            p = mxSaxSkipWs(p);
                            p = mxSaxReadQuoted(p, epub, 128);
                            p = mxSaxSkipWs(p);
                            p = mxSaxReadQuoted(p, esys, 128);
                        } else if (_wcsnicmp(p, L"SYSTEM", 6) == 0) {
                            p += 6;
                            p = mxSaxSkipWs(p);
                            p = mxSaxReadQuoted(p, esys, 128);
                        }
                        p = mxSaxSkipWs(p);
                        if (_wcsnicmp(p, L"NDATA", 5) == 0) {
                            p += 5;
                            p = mxSaxReadToken(p, notation, 128);
                        }
                        while (*p && *p != L'>') p++;
                        if (*p == L'>') p++;
                        VARIANT a[3];
                        for (int i = 0; i < 3; i++) VariantInit(&a[i]);
                        mxSetBstr(&a[0], nm);
                        mxSetBstr(&a[1], epub);
                        mxSetBstr(&a[2], esys);
                        mxSaxNotify(r, r->declHandler, 1370, 3, a);
                        mxSaxClearArgs(a, 3);
                        if (notation[0]) {
                            VARIANT b[4];
                            for (int i = 0; i < 4; i++) VariantInit(&b[i]);
                            mxSetBstr(&b[0], nm);
                            mxSetBstr(&b[1], epub);
                            mxSetBstr(&b[2], esys);
                            mxSetBstr(&b[3], notation);
                            mxSaxNotify(r, r->dtdHandler, 1336, 4, b);
                            mxSaxClearArgs(b, 4);
                        }
                    }
                } else if (_wcsicmp(kw, L"NOTATION") == 0) {
                    wchar_t nm[128];
                    p = mxSaxReadToken(p, nm, 128);
                    wchar_t npub[128];
                    wchar_t nsys[128];
                    npub[0] = 0;
                    nsys[0] = 0;
                    p = mxSaxSkipWs(p);
                    if (_wcsnicmp(p, L"PUBLIC", 6) == 0) {
                        p += 6;
                        p = mxSaxSkipWs(p);
                        p = mxSaxReadQuoted(p, npub, 128);
                        p = mxSaxSkipWs(p);
                        if (*p == L'"' || *p == L'\'') p = mxSaxReadQuoted(p, nsys, 128);
                    } else if (_wcsnicmp(p, L"SYSTEM", 6) == 0) {
                        p += 6;
                        p = mxSaxSkipWs(p);
                        p = mxSaxReadQuoted(p, nsys, 128);
                    }
                    while (*p && *p != L'>') p++;
                    if (*p == L'>') p++;
                    VARIANT a[3];
                    for (int i = 0; i < 3; i++) VariantInit(&a[i]);
                    mxSetBstr(&a[0], nm);
                    mxSetBstr(&a[1], npub);
                    mxSetBstr(&a[2], nsys);
                    mxSaxNotify(r, r->dtdHandler, 1335, 3, a);
                    mxSaxClearArgs(a, 3);
                } else {
                    while (*p && *p != L'>') p++;
                    if (*p == L'>') p++;
                }
            } else if (*p == L']') {
                p++;
                break;
            } else {
                p++;
            }
        }
    }
    mxSaxNotify(r, r->lexicalHandler, 1359, 0, NULL);
}

static void mxSaxWalk(MxSaxReader* r, MxNode* n) {
    if (!r || !n) return;
    for (int i = 0; i < n->nkids; i++) {
        MxNode* k = n->kids[i];
        if (!k) continue;
        if (k->ntype == MX_N_ELEMENT) {
            mxSaxStartElement(r, k);
            mxSaxWalk(r, k);
            mxSaxEndElement(r, k);
        } else if (k->ntype == MX_N_DOCTYPE) {
            mxSaxDoctype(r, k);
        } else if (k->ntype == MX_N_COMMENT) {
            if (r->lexicalHandler) {
                VARIANT a[1];
                VariantInit(&a[0]);
                mxSetBstr(&a[0], k->value ? k->value : L"");
                mxSaxNotify(r, r->lexicalHandler, 1364, 1, a);
                mxSaxClearArgs(a, 1);
            }
        } else if (k->ntype == MX_N_CDATA) {
            mxSaxNotify(r, r->lexicalHandler, 1362, 0, NULL);
            if (k->value && k->value[0]) mxSaxCharacters(r, k->value);
            mxSaxNotify(r, r->lexicalHandler, 1363, 0, NULL);
        } else if (k->ntype == MX_N_TEXT) {
            if (k->value && k->value[0]) mxSaxCharacters(r, k->value);
        } else if (k->ntype == MX_N_PI) {
            mxSaxPI(r, k->name ? k->name : L"", k->value ? k->value : L"");
        } else if (k->ntype == MX_N_ENTITYREF) {
            if (r->lexicalHandler) {
                VARIANT a[1];
                VariantInit(&a[0]);
                mxSetBstr(&a[0], k->name ? k->name : L"");
                mxSaxNotify(r, r->lexicalHandler, 1360, 1, a);
                mxSaxNotify(r, r->lexicalHandler, 1361, 1, a);
                mxSaxClearArgs(a, 1);
            }
        }
    }
}

static int mxSaxParseText(MxSaxReader* r, const wchar_t* text) {
    if (!r || !text) return 0;
    MxDoc* doc = mxNewDoc();
    if (!doc) return 0;
    int ok = mxParseIntoDoc(doc, text);
    if (ok) {
        if (r->contentHandler) {
            MxSaxLoc* loc = mxNewSaxLoc();
            if (loc) {
                loc->line = 1;
                loc->col = 0;
                mxSetStr(&loc->systemId, doc->url ? doc->url : L"");
            }
            VARIANT lv;
            VariantInit(&lv);
            if (loc) {
                lv.vt = VT_DISPATCH;
                lv.pdispVal = (IDispatch*)loc;
            }
            if (!mxSaxInvokePut(r->contentHandler, 1322, L"documentLocator", &lv))
                mxSaxInvoke(r->contentHandler, 1334, L"putDocumentLocator", 1, &lv, NULL);
            if (loc) mxRelease((MxObj*)loc);
            mxSaxInvoke(r->contentHandler, 1323, L"startDocument", 0, NULL, NULL);
            mxSaxWalk(r, (MxNode*)doc);
            mxSaxInvoke(r->contentHandler, 1324, L"endDocument", 0, NULL, NULL);
        }
    } else if (r->errorHandler) {
        MxParseErr* pe = mxDocEnsureParseErr(doc);
        MxSaxLoc* loc = mxNewSaxLoc();
        if (loc && pe) {
            loc->line = pe->line;
            loc->col = pe->linepos;
            mxSetStr(&loc->systemId, pe->url ? pe->url : L"");
        }
        VARIANT args[3];
        VariantInit(&args[0]); VariantInit(&args[1]); VariantInit(&args[2]);
        args[0].vt = VT_DISPATCH;
        args[0].pdispVal = loc ? (IDispatch*)loc : NULL;
        mxSetBstr(&args[1], pe && pe->reason ? pe->reason : L"parse error");
        args[2].vt = VT_I4;
        args[2].lVal = pe ? pe->errorCode : -1;
        mxSaxInvoke(r->errorHandler, 1340, L"fatalError", 3, args, NULL);
        mxSaxClearArgs(args, 3);
    }
    mxRelease((MxObj*)doc);
    return ok;
}

static HRESULT mxInvokeSaxReader(MxSaxReader* r, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) {
        VARIANT* v = mxPutVal(dp);
        switch (dispid) {
        case 1286: mxSaxSetHandler(&r->entityResolver, mxArgObj(v)); return S_OK;
        case 1287: mxSaxSetHandler(&r->contentHandler, mxArgObj(v)); return S_OK;
        case 1288: mxSaxSetHandler(&r->dtdHandler, mxArgObj(v)); return S_OK;
        case 1289: mxSaxSetHandler(&r->errorHandler, mxArgObj(v)); return S_OK;
        case 1290: { wchar_t* ow = NULL; const wchar_t* t = mxArgStr(v, &ow); mxSetStr(&r->baseURL, t ? t : L""); if (ow) free(ow); return S_OK; }
        case 1291: { wchar_t* ow = NULL; const wchar_t* t = mxArgStr(v, &ow); mxSetStr(&r->secureBaseURL, t ? t : L""); if (ow) free(ow); return S_OK; }
        case 1502: mxSaxSetHandler(&r->entityResolver, mxArgObj(v)); return S_OK;
        case 1504: mxSaxSetHandler(&r->contentHandler, mxArgObj(v)); return S_OK;
        case 1506: mxSaxSetHandler(&r->dtdHandler, mxArgObj(v)); return S_OK;
        case 1508: mxSaxSetHandler(&r->errorHandler, mxArgObj(v)); return S_OK;
        case 1510: { wchar_t* ow = NULL; const wchar_t* t = mxArgStr(v, &ow); mxSetStr(&r->baseURL, t ? t : L""); if (ow) free(ow); return S_OK; }
        case 1512: { wchar_t* ow = NULL; const wchar_t* t = mxArgStr(v, &ow); mxSetStr(&r->secureBaseURL, t ? t : L""); if (ow) free(ow); return S_OK; }
        case 1514: return S_OK;
        case 1515: mxSaxSetHandler(&r->lexicalHandler, mxArgObj(v)); return S_OK;
        case 1516: mxSaxSetHandler(&r->declHandler, mxArgObj(v)); return S_OK;
        default: return DISP_E_MEMBERNOTFOUND;
        }
    }
    switch (dispid) {
    case 1282: mxSetBool(result, 0); return S_OK;          // getFeature
    case 1283: mxSetEmpty(result); return S_OK;            // putFeature
    case 1284: mxSetNull(result); return S_OK;             // getProperty
    case 1285: { // putProperty(name, value) -- b972: lexical/declaration handler properties
        wchar_t* ow = NULL;
        const wchar_t* nm = mxArgStr(mxArgAt(dp, 0), &ow);
        VARIANT* v = mxArgAt(dp, 1);
        if (nm) {
            if (mxEnds(nm, L"lexical-handler")) mxSaxSetHandler(&r->lexicalHandler, mxArgObj(v));
            else if (mxEnds(nm, L"declaration-handler")) mxSaxSetHandler(&r->declHandler, mxArgObj(v));
        }
        if (ow) free(ow);
        mxSetEmpty(result);
        return S_OK;
    }
    case 1286: mxSetExtObj(result, r->entityResolver); return S_OK;
    case 1287: mxSetExtObj(result, r->contentHandler); return S_OK;
    case 1288: mxSetExtObj(result, r->dtdHandler); return S_OK;
    case 1289: mxSetExtObj(result, r->errorHandler); return S_OK;
    case 1290: mxSetBstr(result, r->baseURL ? r->baseURL : L""); return S_OK;
    case 1291: mxSetBstr(result, r->secureBaseURL ? r->secureBaseURL : L""); return S_OK;
    case 1292: { // parse(varInput)
        VARIANT* v = mxArgAt(dp, 0);
        wchar_t* ow = NULL;
        const wchar_t* s = mxArgStr(v, &ow);
        int ok = 0;
        if (s) ok = mxSaxParseText(r, s);
        else {
            void* o = mxArgObj(v);
            if (o && (((MxObj*)o)->kind == MX_K_DOC || ((MxObj*)o)->kind == MX_K_LEGDOC)) {
                wchar_t* x = mxSerializeAlloc((MxNode*)o);
                ok = mxSaxParseText(r, x);
                free(x);
            }
        }
        (void)ok;
        if (ow) free(ow);
        mxSetEmpty(result);
        return S_OK;
    }
    case 1293: { // parseURL(strURL)
        wchar_t* ow = NULL; const wchar_t* u = mxArgStr(mxArgAt(dp, 0), &ow);
        if (u) {
            wchar_t* text = NULL;
            if (mxStarts(u, L"http://") || mxStarts(u, L"https://")) text = mxFetchUrlText(u);
            else if (_wcsnicmp(u, L"res://", 6) == 0) {
                wchar_t rp[4096];
                text = mxResToPath(u, rp, 4096) ? mxReadFileText(rp, NULL) : NULL;
            } else text = mxReadFileText(u, NULL);
            if (text) { mxSaxParseText(r, text); free(text); }
        }
        if (ow) free(ow);
        mxSetEmpty(result);
        return S_OK;
    }
    case 1398: r->aborted = 1; mxSetEmpty(result); return S_OK;   // abort
    case 1399: r->aborted = 0; mxSetEmpty(result); return S_OK;   // resume
    case 1400: mxSetEmpty(result); return S_OK;                   // suspend
    // b972: vtable-style ISAXXMLReader / ISAXXMLFilter accessors
    case 1501: mxSetExtObj(result, r->entityResolver); return S_OK;
    case 1503: mxSetExtObj(result, r->contentHandler); return S_OK;
    case 1505: mxSetExtObj(result, r->dtdHandler); return S_OK;
    case 1507: mxSetExtObj(result, r->errorHandler); return S_OK;
    case 1509: mxSetBstr(result, r->baseURL ? r->baseURL : L""); return S_OK;
    case 1511: mxSetBstr(result, r->secureBaseURL ? r->secureBaseURL : L""); return S_OK;
    case 1513: mxSetObj(result, NULL); return S_OK;
    case 1515: mxSetExtObj(result, r->lexicalHandler); return S_OK;
    case 1516: mxSetExtObj(result, r->declHandler); return S_OK;
    case 1502: case 1504: case 1506: case 1508: {
        void** slot = (dispid == 1502) ? &r->entityResolver
                    : (dispid == 1504) ? &r->contentHandler
                    : (dispid == 1506) ? &r->dtdHandler : &r->errorHandler;
        mxSaxSetHandler(slot, mxArgObj(mxArgAt(dp, 0)));
        mxSetEmpty(result);
        return S_OK;
    }
    case 1510: {
        wchar_t* ow = NULL;
        const wchar_t* t = mxArgStr(mxArgAt(dp, 0), &ow);
        mxSetStr(&r->baseURL, t ? t : L"");
        if (ow) free(ow);
        mxSetEmpty(result);
        return S_OK;
    }
    case 1512: {
        wchar_t* ow = NULL;
        const wchar_t* t = mxArgStr(mxArgAt(dp, 0), &ow);
        mxSetStr(&r->secureBaseURL, t ? t : L"");
        if (ow) free(ow);
        mxSetEmpty(result);
        return S_OK;
    }
    case 1514: mxSetEmpty(result); return S_OK;
    default: return DISP_E_MEMBERNOTFOUND;
    }
}

static HRESULT mxInvokeSaxAttrs(MxSaxAttrs* a, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) {
        VARIANT* v = mxPutVal(dp);
        if (dispid == 1344 && v) { a->count = mxArgLong(v, a->count); return S_OK; }
        return DISP_E_MEMBERNOTFOUND;
    }
    switch (dispid) {
    case 1344: mxSetInt(result, a->count); return S_OK;
    case 1345: case 1346: case 1347: case 1350: case 1353: { // getURI/getLocalName/getQName/getType/getValue(index)
        int idx = mxArgLong(mxArgAt(dp, 0), -1);
        if (idx < 0 || idx >= a->count) { mxSetBstr(result, L""); return S_OK; }
        const wchar_t* t = (dispid == 1345) ? a->items[idx].uri
                          : (dispid == 1346) ? a->items[idx].local
                          : (dispid == 1347) ? a->items[idx].qname
                          : (dispid == 1350) ? a->items[idx].type : a->items[idx].value;
        mxSetBstr(result, t ? t : L"");
        return S_OK;
    }
    case 1348: case 1351: case 1354: { // getIndexFromName / getTypeFromName / getValueFromName(uri, local)
        wchar_t* ow0 = NULL; wchar_t* ow1 = NULL;
        const wchar_t* uri = mxArgStr(mxArgAt(dp, 0), &ow0);
        const wchar_t* loc = mxArgStr(mxArgAt(dp, 1), &ow1);
        int hit = -1;
        for (int i = 0; i < a->count; i++) {
            if (mxEq(a->items[i].uri, uri) && mxEq(a->items[i].local, loc)) { hit = i; break; }
        }
        if (dispid == 1348) mxSetInt(result, hit);
        else if (hit < 0) mxSetBstr(result, L"");
        else mxSetBstr(result, dispid == 1351 ? (a->items[hit].type ? a->items[hit].type : L"")
                                              : (a->items[hit].value ? a->items[hit].value : L""));
        if (ow0) free(ow0);
        if (ow1) free(ow1);
        return S_OK;
    }
    case 1349: case 1352: case 1355: { // getIndexFromQName / getTypeFromQName / getValueFromQName(qname)
        wchar_t* ow = NULL; const wchar_t* qn = mxArgStr(mxArgAt(dp, 0), &ow);
        int hit = -1;
        for (int i = 0; i < a->count; i++) {
            if (mxEq(a->items[i].qname, qn)) { hit = i; break; }
        }
        if (dispid == 1349) mxSetInt(result, hit);
        else if (hit < 0) mxSetBstr(result, L"");
        else mxSetBstr(result, dispid == 1352 ? (a->items[hit].type ? a->items[hit].type : L"")
                                              : (a->items[hit].value ? a->items[hit].value : L""));
        if (ow) free(ow);
        return S_OK;
    }
    case 1373: { // addAttribute(uri, local, qname, type, value)
        wchar_t* o0 = NULL; wchar_t* o1 = NULL; wchar_t* o2 = NULL; wchar_t* o3 = NULL; wchar_t* o4 = NULL;
        const wchar_t* u = mxArgStr(mxArgAt(dp, 0), &o0);
        const wchar_t* l = mxArgStr(mxArgAt(dp, 1), &o1);
        const wchar_t* q = mxArgStr(mxArgAt(dp, 2), &o2);
        const wchar_t* t = mxArgStr(mxArgAt(dp, 3), &o3);
        const wchar_t* v = mxArgStr(mxArgAt(dp, 4), &o4);
        mxSaxAttrAdd(a, u, l, q, t, v);
        if (o0) free(o0); if (o1) free(o1); if (o2) free(o2); if (o3) free(o3); if (o4) free(o4);
        mxSetEmpty(result);
        return S_OK;
    }
    case 1374: { // clear
        for (int i = 0; i < a->count; i++) {
            free(a->items[i].uri); free(a->items[i].local); free(a->items[i].qname);
            free(a->items[i].type); free(a->items[i].value);
        }
        a->count = 0;
        mxSetEmpty(result);
        return S_OK;
    }
    case 1375: { // removeAttribute(index)
        int idx = mxArgLong(mxArgAt(dp, 0), -1);
        if (idx >= 0 && idx < a->count) {
            free(a->items[idx].uri); free(a->items[idx].local); free(a->items[idx].qname);
            free(a->items[idx].type); free(a->items[idx].value);
            for (int i = idx; i + 1 < a->count; i++) a->items[i] = a->items[i + 1];
            a->count--;
        }
        mxSetEmpty(result);
        return S_OK;
    }
    case 1376: { // setAttribute(index, uri, local, qname, type, value)
        int idx = mxArgLong(mxArgAt(dp, 0), -1);
        wchar_t* o1 = NULL; wchar_t* o2 = NULL; wchar_t* o3 = NULL; wchar_t* o4 = NULL; wchar_t* o5 = NULL;
        const wchar_t* u = mxArgStr(mxArgAt(dp, 1), &o1);
        const wchar_t* l = mxArgStr(mxArgAt(dp, 2), &o2);
        const wchar_t* q = mxArgStr(mxArgAt(dp, 3), &o3);
        const wchar_t* t = mxArgStr(mxArgAt(dp, 4), &o4);
        const wchar_t* v = mxArgStr(mxArgAt(dp, 5), &o5);
        if (idx >= 0 && idx < a->count) {
            mxSetStr(&a->items[idx].uri, u ? u : L"");
            mxSetStr(&a->items[idx].local, l ? l : L"");
            mxSetStr(&a->items[idx].qname, q ? q : L"");
            mxSetStr(&a->items[idx].type, t ? t : L"CDATA");
            mxSetStr(&a->items[idx].value, v ? v : L"");
        }
        if (o1) free(o1); if (o2) free(o2); if (o3) free(o3); if (o4) free(o4); if (o5) free(o5);
        mxSetEmpty(result);
        return S_OK;
    }
    case 1377: { // setAttributes(varAtts)
        void* o = mxArgObj(mxArgAt(dp, 0));
        if (o && ((MxObj*)o)->kind == MX_K_SAXATTRS) {
            MxSaxAttrs* src = (MxSaxAttrs*)o;
            for (int i = 0; i < a->count; i++) {
                free(a->items[i].uri); free(a->items[i].local); free(a->items[i].qname);
                free(a->items[i].type); free(a->items[i].value);
            }
            a->count = 0;
            for (int i = 0; i < src->count; i++)
                mxSaxAttrAdd(a, src->items[i].uri, src->items[i].local, src->items[i].qname,
                             src->items[i].type, src->items[i].value);
        }
        mxSetEmpty(result);
        return S_OK;
    }
    case 1383: { // addAttributeFromIndex(varAtts, nIndex)
        void* o = mxArgObj(mxArgAt(dp, 0));
        int idx = mxArgLong(mxArgAt(dp, 1), -1);
        if (o && ((MxObj*)o)->kind == MX_K_SAXATTRS) {
            MxSaxAttrs* src = (MxSaxAttrs*)o;
            if (idx >= 0 && idx < src->count)
                mxSaxAttrAdd(a, src->items[idx].uri, src->items[idx].local, src->items[idx].qname,
                             src->items[idx].type, src->items[idx].value);
        }
        mxSetEmpty(result);
        return S_OK;
    }
    case 1356: { // getName(index) -> QName (C3 IDispatch adaptation of ISAXAttributes::getName)
        int idx = mxArgLong(mxArgAt(dp, 0), -1);
        if (idx < 0 || idx >= a->count) { mxSetBstr(result, L""); return S_OK; }
        mxSetBstr(result, a->items[idx].qname ? a->items[idx].qname : L"");
        return S_OK;
    }
    case 1378: case 1379: case 1380: case 1381: case 1382: { // setLocalName/setQName/setType/setURI/setValue(index, s)
        int idx = mxArgLong(mxArgAt(dp, 0), -1);
        wchar_t* ow = NULL; const wchar_t* s = mxArgStr(mxArgAt(dp, 1), &ow);
        if (idx >= 0 && idx < a->count) {
            wchar_t** slot = (dispid == 1378) ? &a->items[idx].local
                           : (dispid == 1379) ? &a->items[idx].qname
                           : (dispid == 1380) ? &a->items[idx].type
                           : (dispid == 1381) ? &a->items[idx].uri : &a->items[idx].value;
            mxSetStr(slot, s ? s : L"");
        }
        if (ow) free(ow);
        mxSetEmpty(result);
        return S_OK;
    }
    default: return DISP_E_MEMBERNOTFOUND;
    }
}

static HRESULT mxInvokeSaxLoc(MxSaxLoc* l, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    (void)flags; (void)dp;
    switch (dispid) {
    case 1313: mxSetInt(result, l->col); return S_OK;
    case 1314: mxSetInt(result, l->line); return S_OK;
    case 1315: mxSetBstr(result, l->publicId ? l->publicId : L""); return S_OK;
    case 1316: mxSetBstr(result, l->systemId ? l->systemId : L""); return S_OK;
    default: return DISP_E_MEMBERNOTFOUND;
    }
}

// ---- XMLParser (C3 IDispatch surface) -------------------------------------

static MxXmlParser* mxNewXmlParser(void) {
    MxXmlParser* xp = (MxXmlParser*)mxNewObj(MX_K_XMLPARSER, sizeof(MxXmlParser));
    if (!xp) return NULL;
    xp->doc = mxNewDoc();
    if (!xp->doc) { mxRelease((MxObj*)xp); return NULL; }
    xp->charset = mxDup(L"UTF-8");
    xp->reason = mxDup(L"");
    xp->readyState = 0;
    return xp;
}

static void mxXpSyncErr(MxXmlParser* xp, int ok) {
    MxParseErr* pe = mxDocEnsureParseErr(xp->doc);
    xp->readyState = 4;
    if (ok) {
        xp->errorCode = 0;
        mxSetStr(&xp->reason, L"");
        xp->line = xp->linepos = xp->filepos = 0;
    } else if (pe) {
        xp->errorCode = pe->errorCode;
        mxSetStr(&xp->reason, pe->reason ? pe->reason : L"");
        xp->line = pe->line;
        xp->linepos = pe->linepos;
        xp->filepos = pe->filepos;
    }
}

static HRESULT mxInvokeXmlParser(MxXmlParser* xp, int dispid, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    MxDoc* d = xp->doc;
    int isPut = (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    if (isPut) {
        VARIANT* v = mxPutVal(dp);
        switch (dispid) {
        case 9: d->async = mxArgBool(v, 0) ? 1 : 0; return S_OK;
        case 10: d->validateOnParse = mxArgBool(v, 0) ? 1 : 0; return S_OK;
        case 11: d->resolveExternals = mxArgBool(v, 0) ? 1 : 0; return S_OK;
        case 12: d->preserveWhiteSpace = mxArgBool(v, 0) ? 1 : 0; return S_OK;
        case 13: {
            wchar_t* ow = NULL; const wchar_t* s = mxArgStr(v, &ow);
            mxSetStr(&xp->charset, s ? s : L"");
            if (ow) free(ow);
            return S_OK;
        }
        case 14: {
            wchar_t* ow = NULL; const wchar_t* s = mxArgStr(v, &ow);
            mxSetStr(&d->url, s ? s : L"");
            if (ow) free(ow);
            return S_OK;
        }
        default: return DISP_E_MEMBERNOTFOUND;
        }
    }
    switch (dispid) {
    case 1: mxSetBstr(result, L"3.0"); return S_OK;
    case 2: case 4: { // parse / loadXML
        wchar_t* ow = NULL; const wchar_t* s = mxArgStr(mxArgAt(dp, 0), &ow);
        int ok = 0;
        if (s) {
            mxSetStr(&xp->srcText, s);
            ok = mxParseIntoDoc(d, s);
        }
        mxXpSyncErr(xp, ok);
        if (ow) free(ow);
        mxSetBool(result, ok ? -1 : 0);
        return S_OK;
    }
    case 3: { // load
        int ok = mxDocLoadVariant(d, mxArgAt(dp, 0));
        mxXpSyncErr(xp, ok);
        mxSetBool(result, ok ? -1 : 0);
        return S_OK;
    }
    case 5: { // xml
        if (xp->srcText && xp->srcText[0]) {
            mxSetBstr(result, xp->srcText);
        } else {
            wchar_t* x = mxSerializeAlloc((MxNode*)d);
            mxSetBstrTake(result, SysAllocString(x ? x : L""));
            free(x);
        }
        return S_OK;
    }
    case 6: { // documentElement
        MxNode* root = NULL;
        for (int i = 0; i < ((MxNode*)d)->nkids; i++)
            if (((MxNode*)d)->kids[i] && ((MxNode*)d)->kids[i]->ntype == MX_N_ELEMENT) { root = ((MxNode*)d)->kids[i]; break; }
        mxSetObj(result, root ? (MxObj*)root : NULL);
        return S_OK;
    }
    case 7: mxSetObj(result, (MxObj*)mxDocEnsureParseErr(d)); return S_OK;
    case 8: mxSetInt(result, xp->readyState); return S_OK;
    case 9: mxSetBool(result, d->async ? -1 : 0); return S_OK;
    case 10: mxSetBool(result, d->validateOnParse ? -1 : 0); return S_OK;
    case 11: mxSetBool(result, d->resolveExternals ? -1 : 0); return S_OK;
    case 12: mxSetBool(result, d->preserveWhiteSpace ? -1 : 0); return S_OK;
    case 13: mxSetBstr(result, xp->charset ? xp->charset : L""); return S_OK;
    case 14: mxSetBstr(result, d->url ? d->url : L""); return S_OK;
    case 15: mxSetInt(result, xp->line); return S_OK;
    case 16: mxSetInt(result, xp->linepos); return S_OK;
    case 17: mxSetInt(result, xp->filepos); return S_OK;
    case 18: mxSetInt(result, xp->errorCode); return S_OK;
    case 19: mxSetBstr(result, xp->reason ? xp->reason : L""); return S_OK;
    default: return DISP_E_MEMBERNOTFOUND;
    }
}

static HRESULT STDMETHODCALLTYPE mx_Invoke(IDispatch* This, DISPID dispid, REFIID riid, LCID lcid,
                                           WORD flags, DISPPARAMS* dp, VARIANT* result,
                                           EXCEPINFO* excep, UINT* argErr) {
    (void)riid; (void)lcid; (void)excep; (void)argErr;
    MxObj* o = (MxObj*)This;
    if (!o) return E_POINTER;
    if (result) VariantInit(result);
    switch (o->kind) {
    case MX_K_DOC:       return mxInvokeDoc((MxDoc*)o, dispid, flags, dp, result);
    case MX_K_NODE:      return mxInvokeNode((MxNode*)o, dispid, flags, dp, result);
    case MX_K_NODELIST:
    case MX_K_SELECTION: return mxInvokeNodeList((MxNodeList*)o, dispid, flags, dp, result);
    case MX_K_ATTRMAP:   return mxInvokeAttrMap((MxAttrMap*)o, dispid, flags, dp, result);
    case MX_K_PARSEERR:  return mxInvokeParseErr((MxParseErr*)o, dispid, flags, dp, result);
    case MX_K_ERRCOL:    return mxInvokeErrCol((MxErrCol*)o, dispid, flags, dp, result);
    case MX_K_SCHEMA:    return mxInvokeSchema((MxSchema*)o, dispid, flags, dp, result);
    case MX_K_SCHEMAOBJ: return mxInvokeSchemaObj((MxSchemaObj*)o, dispid, flags, dp, result);
    case MX_K_SCHEMAICOLL:
    case MX_K_SCHEMASTRCOLL: return mxInvokeSchemaColl((MxSchemaColl*)o, dispid, flags, dp, result);
    case MX_K_IMPL:      return mxInvokeImpl((MxImpl*)o, dispid, flags, dp, result);
    case MX_K_WRITER:    return mxInvokeWriter((MxWriter*)o, dispid, flags, dp, result);
    case MX_K_XHR:       return mxInvokeXhr((MxXhr*)o, dispid, flags, dp, result);
    case MX_K_XSLTPL:    return mxInvokeXslTpl((MxXslTpl*)o, dispid, flags, dp, result);
    case MX_K_XSLPROC:   return mxInvokeXslProc((MxXslProc*)o, dispid, flags, dp, result);
    case MX_K_LEGDOC:    return mxInvokeLegDoc((MxLegDoc*)o, dispid, flags, dp, result);
    case MX_K_LEGELEM:   return mxInvokeLegElem((MxNode*)o, dispid, flags, dp, result);
    case MX_K_LEGCOLL:   return mxInvokeLegColl((MxLegColl*)o, dispid, flags, dp, result);
    case MX_K_LEGATTR:   return mxInvokeLegAttr((MxLegAttr*)o, dispid, flags, dp, result);
    case MX_K_NSMGR:     return mxInvokeNsMgr((MxNsMgr*)o, dispid, flags, dp, result);
    case MX_K_NSPREFIX:  return mxInvokeNsPrefix((MxNsPrefix*)o, dispid, flags, dp, result);
    case MX_K_XMLPARSER: return mxInvokeXmlParser((MxXmlParser*)o, dispid, flags, dp, result);
    case MX_K_DSO:       return mxInvokeDso((MxDso*)o, dispid, flags, dp, result);
    case MX_K_SAXREADER: return mxInvokeSaxReader((MxSaxReader*)o, dispid, flags, dp, result);
    case MX_K_SAXATTRS:  return mxInvokeSaxAttrs((MxSaxAttrs*)o, dispid, flags, dp, result);
    case MX_K_SAXLOC:    return mxInvokeSaxLoc((MxSaxLoc*)o, dispid, flags, dp, result);
    default:             return DISP_E_MEMBERNOTFOUND;
    }
}

// ---------------------------------------------------------------------------
// b964: DOMDocument WithEvents 连接点实现（IConnectionPointContainer + IConnectionPoint）
// ---------------------------------------------------------------------------
static HRESULT STDMETHODCALLTYPE mxCpc_QI(IUnknown* This, REFIID riid, void** ppv) {
    if (!ppv) return E_POINTER;
    if (IsEqualIID(riid, &IID_MxCpc) || IsEqualIID(riid, &IID_IUnknown)) { *ppv = This; return S_OK; }
    *ppv = NULL;
    return E_NOINTERFACE;
}
static ULONG STDMETHODCALLTYPE mxCpc_AddRef(IUnknown* This) { (void)This; return 1; }
static ULONG STDMETHODCALLTYPE mxCpc_Release(IUnknown* This) { (void)This; return 1; }
static HRESULT STDMETHODCALLTYPE mxCpc_EnumConnectionPoints(IConnectionPointContainer* This, IEnumConnectionPoints** pp) {
    (void)This;
    if (pp) *pp = NULL;
    return E_NOTIMPL;
}
static HRESULT STDMETHODCALLTYPE mxCpc_FindConnectionPoint(IConnectionPointContainer* This, REFIID riid, IConnectionPoint** ppCP) {
    MxCpc* c = (MxCpc*)This;
    if (!ppCP) return E_POINTER;
    *ppCP = NULL;
    if (!c || !c->owner) return E_FAIL;
    if (!IsEqualIID(riid, &IID_MxDocEvents)) return CONNECT_E_NOCONNECTION;
    *ppCP = (IConnectionPoint*)&c->owner->cp;
    return S_OK;
}
static const IConnectionPointContainerVtbl g_mxCpcVtbl = {
    (HRESULT (STDMETHODCALLTYPE*)(IUnknown*, REFIID, void**))mxCpc_QI,
    (ULONG (STDMETHODCALLTYPE*)(IUnknown*))mxCpc_AddRef,
    (ULONG (STDMETHODCALLTYPE*)(IUnknown*))mxCpc_Release,
    mxCpc_EnumConnectionPoints,
    mxCpc_FindConnectionPoint
};

static HRESULT STDMETHODCALLTYPE mxCp_QI(IUnknown* This, REFIID riid, void** ppv) {
    if (!ppv) return E_POINTER;
    if (IsEqualIID(riid, &IID_MxCp) || IsEqualIID(riid, &IID_IUnknown)) { *ppv = This; return S_OK; }
    *ppv = NULL;
    return E_NOINTERFACE;
}
static ULONG STDMETHODCALLTYPE mxCp_AddRef(IUnknown* This) { (void)This; return 1; }
static ULONG STDMETHODCALLTYPE mxCp_Release(IUnknown* This) { (void)This; return 1; }
static HRESULT STDMETHODCALLTYPE mxCp_GetConnectionInterface(IConnectionPoint* This, IID* pIID) {
    (void)This;
    if (!pIID) return E_POINTER;
    *pIID = IID_MxDocEvents;
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE mxCp_GetConnectionPointContainer(IConnectionPoint* This, IConnectionPointContainer** ppCPC) {
    MxCp* c = (MxCp*)This;
    if (!ppCPC) return E_POINTER;
    *ppCPC = (c && c->owner) ? &c->owner->cpc : NULL;
    return (c && c->owner) ? S_OK : E_FAIL;
}
static HRESULT STDMETHODCALLTYPE mxCp_Advise(IConnectionPoint* This, IUnknown* sink, DWORD* cookie) {
    MxCp* c = (MxCp*)This;
    MxDoc* d = c ? c->owner : NULL;
    if (!d || !sink || !cookie) return E_POINTER;
    if (d->eventSink) {
        IUnknown* old = (IUnknown*)d->eventSink;
        d->eventSink = NULL;
        d->eventCookie = 0;
        old->lpVtbl->Release(old);
    }
    d->eventSink = sink;
    sink->lpVtbl->AddRef(sink);
    DWORD n = ++d->nextCookie;
    if (!n) n = ++d->nextCookie;
    if (!n) n = 1;
    d->eventCookie = n;
    *cookie = n;
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE mxCp_Unadvise(IConnectionPoint* This, DWORD cookie) {
    MxCp* c = (MxCp*)This;
    MxDoc* d = c ? c->owner : NULL;
    if (!d) return E_POINTER;
    if (!d->eventSink || cookie != d->eventCookie) return CONNECT_E_NOCONNECTION;
    IUnknown* old = (IUnknown*)d->eventSink;
    d->eventSink = NULL;
    d->eventCookie = 0;
    old->lpVtbl->Release(old);
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE mxCp_EnumConnections(IConnectionPoint* This, IEnumConnections** pp) {
    (void)This;
    if (pp) *pp = NULL;
    return E_NOTIMPL;
}
static const IConnectionPointVtbl g_mxCpVtbl = {
    (HRESULT (STDMETHODCALLTYPE*)(IUnknown*, REFIID, void**))mxCp_QI,
    (ULONG (STDMETHODCALLTYPE*)(IUnknown*))mxCp_AddRef,
    (ULONG (STDMETHODCALLTYPE*)(IUnknown*))mxCp_Release,
    mxCp_GetConnectionInterface,
    mxCp_GetConnectionPointContainer,
    mxCp_Advise,
    mxCp_Unadvise,
    mxCp_EnumConnections
};

static const IDispatchVtbl g_mxVtbl = {
    (HRESULT (STDMETHODCALLTYPE*)(IUnknown*, REFIID, void**))mx_QI,
    (ULONG (STDMETHODCALLTYPE*)(IUnknown*))mx_AddRef,
    (ULONG (STDMETHODCALLTYPE*)(IUnknown*))mx_Release,
    mx_GetTypeInfoCount,
    mx_GetTypeInfo,
    mx_GetIDsOfNames,
    mx_Invoke
};

// ===========================================================================
// ProgID / CLSID / class-name mapping (version-agnostic)
// ===========================================================================

// Normalize a class / ProgID: strip library prefix and any version suffix
// (.3.0 / .6.0 / .26 / trailing digits / "Class").
static void mxNormClass(const wchar_t* raw, wchar_t* out, int cap) {
    out[0] = 0;
    if (!raw || !*raw || cap < 2) return;
    const wchar_t* p = raw;
    // strip known library prefixes
    static const wchar_t* prefs[] = { L"msxml2.", L"msxml.", L"microsoft.", L"msxml2", L"msxml" };
    for (int i = 0; i < 5; i++) {
        size_t n = wcslen(prefs[i]);
        if (_wcsnicmp(p, prefs[i], n) == 0) { p += n; break; }
    }
    if (p == raw) {
        // also strip "Msxml2." case-insensitively already handled; if raw starts with "MSXML2." ok
    }
    int k = 0;
    while (*p && *p != L'.' && k < cap - 1) {
        wchar_t c = *p++;
        if (c >= L'A' && c <= L'Z') c = (wchar_t)(c - L'A' + L'a');
        out[k++] = c;
    }
    out[k] = 0;
    // strip trailing "class"
    if (k > 5 && _wcsicmp(out + k - 5, L"class") == 0) { out[k - 5] = 0; k -= 5; }
    // strip trailing digits (version suffix: 26 / 30 / 40 / 60 ...)
    while (k > 0 && out[k - 1] >= L'0' && out[k - 1] <= L'9') { out[--k] = 0; }
}

// returns: 1=DOMDocument, 2=XMLHTTP, 3=ServerXMLHTTP, 4=XSLTemplate,
//          5=XMLSchemaCache, 6=MXXMLWriter, 0=not ours
static int mxClassKind(const wchar_t* raw) {
    // b968: bare "Msxml" (legacy XMLDocumentClass) -- mxNormClass would strip it to empty
    if (raw && _wcsicmp(raw, L"msxml") == 0) return 7;
    wchar_t c[64];
    mxNormClass(raw, c, 64);
    if (!c[0]) return 0;
    if (wcscmp(c, L"domdocument") == 0 || wcscmp(c, L"xmldom") == 0) return 1;
    if (wcscmp(c, L"freethreadeddomdocument") == 0) return 1;
    if (wcscmp(c, L"xmlhttp") == 0) return 2;
    if (wcscmp(c, L"serverxmlhttp") == 0) return 3;
    if (wcscmp(c, L"xsltemplate") == 0) return 4;
    if (wcscmp(c, L"xmlschemacache") == 0) return 5;
    if (wcscmp(c, L"mxxmlwriter") == 0 || wcscmp(c, L"mxhtmlwriter") == 0) return 6;
    if (wcscmp(c, L"xmldocument") == 0) return 7;          // legacy SOM (Msxml / XMLDocumentClass)
    if (wcscmp(c, L"mxnamespacemanager") == 0) return 8;    // MXNamespaceManager{60}
    if (wcscmp(c, L"xmlparser") == 0) return 9;             // XMLParser{30}
    if (wcscmp(c, L"dsocontrol") == 0 || wcscmp(c, L"xmldso") == 0) return 10; // DSOControl{26,30} / Microsoft.XMLDSO
    if (wcscmp(c, L"saxxmlreader") == 0) return 11;   // SAXXMLReader{30}
    if (wcscmp(c, L"saxattributes") == 0) return 12;  // SAXAttributes{30}
    return 0;
}

typedef struct MxClsidEntry { const wchar_t* clsid; int kind; } MxClsidEntry;
static const MxClsidEntry kMxClsids[] = {
    // DOMDocument family
    { L"{F6D90F11-9C73-11D3-B32E-00C04F990BB4}", 1 },
    { L"{F5078F32-C551-11D3-89B9-0000F81FE221}", 1 },
    { L"{88D96A05-F192-11D4-A65F-0040963251E5}", 1 },
    { L"{2933BF90-7B36-11D2-B20E-00C04F983E60}", 1 },
    { L"{F5078F1B-C551-11D3-89B9-0000F81FE221}", 1 },
    // FreeThreadedDOMDocument family
    { L"{F6D90F12-9C73-11D3-B32E-00C04F990BB4}", 1 },
    { L"{F5078F33-C551-11D3-89B9-0000F81FE221}", 1 },
    { L"{88D96A06-F192-11D4-A65F-0040963251E5}", 1 },
    { L"{2933BF91-7B36-11D2-B20E-00C04F983E60}", 1 },
    { L"{F5078F1C-C551-11D3-89B9-0000F81FE221}", 1 },
    // XMLHTTP family
    { L"{F6D90F16-9C73-11D3-B32E-00C04F990BB4}", 2 },
    { L"{F5078F35-C551-11D3-89B9-0000F81FE221}", 2 },
    { L"{88D96A0A-F192-11D4-A65F-0040963251E5}", 2 },
    { L"{ED8C108E-4349-11D2-91A4-00C04F7969E8}", 2 },
    { L"{F5078F1E-C551-11D3-89B9-0000F81FE221}", 2 },
    // ServerXMLHTTP family
    { L"{AFBA6B42-5692-48EA-8141-DC517DCF0EF1}", 3 },
    { L"{AFB40FFD-B609-40A3-9828-F88BBE11E4E3}", 3 },
    { L"{88D96A0B-F192-11D4-A65F-0040963251E5}", 3 },
    { L"{2E9196BF-13BA-4DD4-91CA-6C571F281495}", 3 },
    // XSLTemplate family
    { L"{2933BF94-7B36-11D2-B20E-00C04F983E60}", 4 },
    { L"{F5078F36-C551-11D3-89B9-0000F81FE221}", 4 },
    { L"{88D96A08-F192-11D4-A65F-0040963251E5}", 4 },
    { L"{F5078F21-C551-11D3-89B9-0000F81FE221}", 4 },
    // XMLSchemaCache family
    { L"{373984C9-B845-449B-91E7-45AC83036ADE}", 5 },
    { L"{F5078F34-C551-11D3-89B9-0000F81FE221}", 5 },
    { L"{88D96A07-F192-11D4-A65F-0040963251E5}", 5 },
    { L"{F5078F1D-C551-11D3-89B9-0000F81FE221}", 5 },
    // MXXMLWriter / MXHTMLWriter family
    { L"{FC220AD8-A72A-4EE8-926E-0B7AD152A020}", 6 },
    { L"{3D813DFE-6C91-4A4E-8F41-04346A841D9C}", 6 },
    { L"{88D96A0F-F192-11D4-A65F-0040963251E5}", 6 },
    { L"{A4C23EC3-6B70-4466-9127-550077239978}", 6 },
    { L"{853D1540-C1A7-4AA9-A226-4D3BD301146D}", 6 },
    { L"{88D96A10-F192-11D4-A65F-0040963251E5}", 6 },
    // legacy Msxml XMLDocumentClass (MSXML 1.0 SOM entry)
    { L"{CFC399AF-D876-11D0-9C10-00C04FC99C8E}", 7 },
    // MXNamespaceManager family (3.0 / 6.0)
    { L"{88D969D5-F192-11D4-A65F-0040963251E5}", 8 },
    { L"{88D96A11-F192-11D4-A65F-0040963251E5}", 8 },
    // XMLParser family (Msxml2.XMLParser / .3.0 / Microsoft.XMLParser.1.0)
    { L"{F5078F19-C551-11D3-89B9-0000F81FE221}", 9 },
    { L"{F5078F31-C551-11D3-89B9-0000F81FE221}", 9 },
    { L"{D2423620-51A0-11D2-9CAF-0060B0EC3D39}", 9 },
    // DSOControl family (2.6 / 3.0 / legacy)
    { L"{F6D90F14-9C73-11D3-B32E-00C04F990BB4}", 10 },
    { L"{F5078F1F-C551-11D3-89B9-0000F81FE221}", 10 },
    { L"{F5078F39-C551-11D3-89B9-0000F81FE221}", 10 },
    // SAX family (SAXXMLReader / SAXAttributes, 3.0 + legacy)
    { L"{079AA557-4A18-424A-8EEE-E39F0A8D41B9}", 11 },
    { L"{3124C396-FB13-4836-A6AD-1317F1713688}", 11 },
    { L"{4DD441AD-526D-4A77-9F1B-9841ED802FB0}", 12 },
    { L"{3E784A01-F3AE-4DC0-9354-9526B9370EBA}", 12 },
};

static int mxClsidKind(const wchar_t* clsid) {
    if (!clsid) return 0;
    for (int i = 0; i < MX_ARRAY_COUNT(kMxClsids); i++) {
        if (_wcsicmp(kMxClsids[i].clsid, clsid) == 0) return kMxClsids[i].kind;
    }
    return 0;
}

static void* mxCreateByKind(int kind) {
    switch (kind) {
    case 1: return (void*)mxNewDoc();
    case 2: return (void*)mxNewXhr(0);
    case 3: return (void*)mxNewXhr(1);
    case 4: {
        MxXslTpl* t = (MxXslTpl*)mxNewObj(MX_K_XSLTPL, sizeof(MxXslTpl));
        return (void*)t;
    }
    case 5: {
        MxSchema* s = (MxSchema*)mxNewObj(MX_K_SCHEMA, sizeof(MxSchema));
        if (s) s->validateOnLoad = 1;
        return (void*)s;
    }
    case 6: return (void*)mxNewWriter();
    case 7: return (void*)mxNewLegDoc();
    case 8: return (void*)mxNewNsMgr();
    case 9: return (void*)mxNewXmlParser();
    case 10: return (void*)mxNewDso();
    case 11: return (void*)mxNewSaxReader();
    case 12: return (void*)mxNewSaxAttrs();
    default: return NULL;
    }
}

static const wchar_t* mxCanonicalProgId(int kind) {
    switch (kind) {
    case 1: return L"Msxml2.DOMDocument";
    case 2: return L"Msxml2.XMLHTTP";
    case 3: return L"Msxml2.ServerXMLHTTP";
    case 4: return L"Msxml2.XSLTemplate";
    case 5: return L"Msxml2.XMLSchemaCache";
    case 6: return L"Msxml2.MXXMLWriter";
    case 7: return L"Msxml.XMLDocument";
    case 8: return L"Msxml2.MXNamespaceManager";
    case 9: return L"Msxml2.XMLParser";
    case 10: return L"Msxml2.DSOControl";
    case 11: return L"Msxml2.SAXXMLReader";
    case 12: return L"Msxml2.SAXAttributes";
    default: return NULL;
    }
}

int vb6_Msxml_IsProgramId(const wchar_t* progId) {
    static int preferMs = -1;
    if (preferMs < 0) preferMs = GetEnvironmentVariableW(L"C3_MSXML_PREFER_MS", NULL, 0) > 0 ? 1 : 0;
    if (preferMs) return 0;   /* A/B switch: fall back to the registered msxml COM server */
    return mxClassKind(progId) != 0;
}

void* vb6_Msxml_NewFromProgId(const wchar_t* progId) {
    int kind = mxClassKind(progId);
    if (!kind) return NULL;
    void* obj = mxCreateByKind(kind);
    if (obj) {
        const wchar_t* canon = mxCanonicalProgId(kind);
        if (canon) vb6_ComRememberProgID(obj, canon);
    }
    return obj;
}

int vb6_Msxml_IsClsid(const wchar_t* clsidStr) {
    return mxClsidKind(clsidStr) != 0;
}

void* vb6_Msxml_NewFromClsid(const wchar_t* clsidStr, const wchar_t* className) {
    int kind = className ? mxClassKind(className) : 0;
    if (!kind) kind = mxClsidKind(clsidStr);
    if (!kind) return NULL;
    void* obj = mxCreateByKind(kind);
    if (obj) {
        const wchar_t* canon = mxCanonicalProgId(kind);
        if (canon) vb6_ComRememberProgID(obj, canon);
    }
    return obj;
}
