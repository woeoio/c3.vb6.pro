// vb6forms_winhttp.c — b962: native WinHttp.WinHttpRequest.5.1 object model.
//
// 依据 ai/114《WinHTTP 5.1 对象模型全枚举（winhttpcom）》，绕开 winhttpcom.dll，
// 直接以 winhttp.dll 的原生 API 落地一个 raw IDispatch 对象：
//   ProgID   : WinHttp.WinHttpRequest.5.1（另接受不带版本后缀的写法）
//   CLSID    : {2087C2F4-2CEF-4953-A8AB-66779B670495}
//   接口成员 : 12 方法 + 6 属性（DID 与 typelib 逐字一致，见下表）
//   枚举     : SecureProtocols 等 4 个枚举的数值直接按 ai/114 §3 解释
//
// 与 winhttpcom 的差异（有意为之，见 ai/114 §3.3 的坑）：
//   * secure protocol 默认不再是历史 SecureProtocol_ALL=0xA8（SSL2|SSL3|TLS1.0）,
//     而是 TLS1.2|TLS1.3 (0x800|0x2000)。若系统/winhttp.dll 不认 TLS1.3 位,
//     自动回退到 TLS1.2 单档。xhr.Option(9) 可逐实例改写。
//   * 不加载 winhttpcom.dll / 不依赖 COM 注册 / 不依赖 Apartment 初始化。
//
// 方法/属性 DID（typelib 实测，chat 3.1/2.1）：
//   1  Open(Method, Url, [Async])
//   2  SetRequestHeader(Header, Value)
//   3  GetResponseHeader(Header) -> String
//   4  GetAllResponseHeaders() -> String
//   5  Send([Body])
//   6  Option(idx) [索引属性, get/put]
//   7  Status (Long, R)
//   8  StatusText (String, R)
//   9  ResponseText (String, R)
//  10  ResponseBody (Variant Byte(), R)
//  11  ResponseStream (Variant IStream, R)
//  12  Abort()
//  13  SetProxy(ProxySetting, [ProxyServer], [BypassList])
//  14  SetCredentials(UserName, Password, Flags)
//  15  WaitForResponse([Timeout]) -> Boolean
//  16  SetTimeouts(Resolve, Connect, Send, Receive)
//  17  SetClientCertificate(ClientCertificate)
//  18  SetAutoLogonPolicy(AutoLogonPolicy)
//
// 未做（记录在案）：IConnectionPointContainer -> IWinHttpRequestEvents (4 事件)。
// WithEvents 需要 IConnectionPointContainer 的 vtable, 这一版先只答方法/属性面。

#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <winhttp.h>
#include <oleauto.h>
#include <oaidl.h>
#include <ocidl.h>
#include <wincrypt.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <wchar.h>
#include <stdint.h>
#include "vb6com.h"

// vb6rtl_com.c — 目的档转换的唯一主人（check_variant_to_string_authority R1）
HRESULT vb6_ComChangeType(VARIANT *dest, const VARIANT *src, VARTYPE want);

#ifndef WINHTTP_FLAG_SECURE_PROTOCOL_TLS1_3
#define WINHTTP_FLAG_SECURE_PROTOCOL_TLS1_3 0x00002000
#endif
#ifndef WINHTTP_OPTION_ENABLE_HTTP_PROTOCOL
#define WINHTTP_OPTION_ENABLE_HTTP_PROTOCOL 133
#endif
#ifndef WINHTTP_ACCESS_TYPE_AUTOMATIC_PROXY
#define WINHTTP_ACCESS_TYPE_AUTOMATIC_PROXY 4
#endif

// ---------------------------------------------------------------------------
// winhttp.dll 动态装载（零 import lib；与 ADO 走 odbc32.dll 同一条路）
// ---------------------------------------------------------------------------
typedef HINTERNET (WINAPI *WH_OPEN)(LPCWSTR, DWORD, LPCWSTR, LPCWSTR, DWORD);
typedef HINTERNET (WINAPI *WH_CONNECT)(HINTERNET, LPCWSTR, INTERNET_PORT, DWORD);
typedef HINTERNET (WINAPI *WH_OPENREQ)(HINTERNET, LPCWSTR, LPCWSTR, LPCWSTR,
                                       LPCWSTR, LPCWSTR const*, DWORD);
typedef BOOL (WINAPI *WH_SENDREQ)(HINTERNET, LPCWSTR, DWORD, LPVOID, DWORD, DWORD, DWORD_PTR);
typedef BOOL (WINAPI *WH_RECVRESP)(HINTERNET, LPVOID);
typedef BOOL (WINAPI *WH_QUERYHDR)(HINTERNET, DWORD, LPCWSTR, LPVOID, LPDWORD, LPDWORD);
typedef BOOL (WINAPI *WH_QUERYAVAIL)(HINTERNET, LPDWORD);
typedef BOOL (WINAPI *WH_READDATA)(HINTERNET, LPVOID, DWORD, LPDWORD);
typedef BOOL (WINAPI *WH_SETOPT)(HINTERNET, DWORD, LPVOID, DWORD);
typedef BOOL (WINAPI *WH_SETCRED)(HINTERNET, DWORD, DWORD, LPCWSTR, LPCWSTR, LPVOID);
typedef BOOL (WINAPI *WH_SETTIMEOUTS)(HINTERNET, int, int, int, int);
typedef BOOL (WINAPI *WH_CLOSE)(HINTERNET);
typedef BOOL (WINAPI *WH_CRACKURL)(LPCWSTR, DWORD, DWORD, LPURL_COMPONENTS);
typedef BOOL (WINAPI *WH_ADDREQHDR)(HINTERNET, LPCWSTR, DWORD, DWORD);

typedef struct WhApi {
    HMODULE       mod;
    WH_OPEN       Open;
    WH_CONNECT    Connect;
    WH_OPENREQ    OpenRequest;
    WH_SENDREQ    SendRequest;
    WH_RECVRESP   ReceiveResponse;
    WH_QUERYHDR   QueryHeaders;
    WH_QUERYAVAIL QueryDataAvailable;
    WH_READDATA   ReadData;
    WH_SETOPT     SetOption;
    WH_SETCRED    SetCredentials;
    WH_SETTIMEOUTS SetTimeouts;
    WH_CLOSE      CloseHandle;
    WH_CRACKURL   CrackUrl;
    WH_ADDREQHDR  AddRequestHeaders;
} WhApi;

static WhApi g_wh;
static volatile LONG g_whState; // 0=未装, 1=装载中, 2=就绪, 3=失败

static int whLoad(void) {
    if (g_whState == 2) return 1;
    LONG prev = InterlockedCompareExchange(&g_whState, 1, 0);
    if (prev != 0) {
        while (g_whState == 1) Sleep(0);
        return g_whState == 2;
    }
    HMODULE m = LoadLibraryW(L"winhttp.dll");
    if (!m) { g_whState = 3; return 0; }
    memset(&g_wh, 0, sizeof(g_wh));
    g_wh.mod = m;
#define WH_SYM(field, name) g_wh.field = (void*)GetProcAddress(m, name)
    WH_SYM(Open, "WinHttpOpen");
    WH_SYM(Connect, "WinHttpConnect");
    WH_SYM(OpenRequest, "WinHttpOpenRequest");
    WH_SYM(SendRequest, "WinHttpSendRequest");
    WH_SYM(ReceiveResponse, "WinHttpReceiveResponse");
    WH_SYM(QueryHeaders, "WinHttpQueryHeaders");
    WH_SYM(QueryDataAvailable, "WinHttpQueryDataAvailable");
    WH_SYM(ReadData, "WinHttpReadData");
    WH_SYM(SetOption, "WinHttpSetOption");
    WH_SYM(SetCredentials, "WinHttpSetCredentials");
    WH_SYM(SetTimeouts, "WinHttpSetTimeouts");
    WH_SYM(CloseHandle, "WinHttpCloseHandle");
    WH_SYM(CrackUrl, "WinHttpCrackUrl");
    WH_SYM(AddRequestHeaders, "WinHttpAddRequestHeaders");
#undef WH_SYM
    if (!g_wh.Open || !g_wh.Connect || !g_wh.OpenRequest || !g_wh.SendRequest
        || !g_wh.ReceiveResponse || !g_wh.QueryHeaders || !g_wh.QueryDataAvailable
        || !g_wh.ReadData || !g_wh.SetOption || !g_wh.CloseHandle || !g_wh.CrackUrl) {
        g_whState = 3;
        return 0;
    }
    g_whState = 2;
    return 1;
}

// ---------------------------------------------------------------------------
// 对象
// ---------------------------------------------------------------------------
// ---------------------------------------------------------------------------
// 事件连接点（WithEvents / IWinHttpRequestEvents）
// ---------------------------------------------------------------------------
// ai/114 §2.2: 事件源接口 IWinHttpRequestEvents {F97F4E15-B787-4212-80D1-D380CBBF982E},
// vtable 顺序 OnResponseStart(3) / OnResponseDataAvailable(4) / OnResponseFinished(5) / OnError(6)
// （前 3 格是 IUnknown）。VB6 WithEvents 的接入点是:
//   vb6_ComAdvise → obj->QI(IConnectionPointContainer) → FindConnectionPoint(源 IID)
//                 → IConnectionPoint::Advise(sink,&cookie)
static const IID IID_WhCpc = {0xB196B284, 0xBAB4, 0x101A, {0xB6,0x9C,0x00,0xAA,0x00,0x34,0x1D,0x07}};
static const IID IID_WhCp  = {0xB196B286, 0xBAB4, 0x101A, {0xB6,0x9C,0x00,0xAA,0x00,0x34,0x1D,0x07}};
static const IID IID_WhEvt = {0xF97F4E15, 0xB787, 0x4212, {0x80,0xD1,0xD3,0x80,0xCB,0xBF,0x98,0x2E}};

#ifndef CONNECT_E_NOCONNECTION
#define CONNECT_E_NOCONNECTION ((HRESULT)0x80040200L)
#endif

#define WH_K_REQ 1

#define WH_OPT_COUNT 20
#define WH_OPT_SECURE_PROTOCOLS 9

// 现代默认: TLS1.2 | TLS1.3（不再含 SSL2/SSL3/TLS1.0/TLS1.1）
#define WH_TLS_MODERN (WINHTTP_FLAG_SECURE_PROTOCOL_TLS1_2 | WINHTTP_FLAG_SECURE_PROTOCOL_TLS1_3)

typedef struct WhObj WhObj;
typedef struct WhCpc { IConnectionPointContainerVtbl* lpVtbl; WhObj* owner; } WhCpc;
typedef struct WhCp  { IConnectionPointVtbl* lpVtbl; WhObj* owner; } WhCp;

struct WhObj {
    IDispatchVtbl* lpVtbl;
    LONG  ref;
    int   kind;

    // options 19 项, 下标即 ai/114 §3.1 的枚举值
    VARIANT opts[WH_OPT_COUNT];

    // 配置
    wchar_t* reqHeaders;      // 累积的请求头 (CRLF 分隔)
    int      proxySetting;    // 0 preconfig, 1 direct, 2 local proxy, 3 pac; -1 未设
    wchar_t* proxyServer;
    wchar_t* bypassList;
    wchar_t* userName;
    wchar_t* password;
    LONG     authTarget;      // 0 server, 1 proxy
    wchar_t* clientCert;
    LONG     autoLogonPolicy; // -1 未设
    BOOL     timeoutsSet;
    int      tmoResolve, tmoConnect, tmoSend, tmoReceive;

    // 请求态
    HINTERNET hSession;
    HINTERNET hConnect;
    HINTERNET hRequest;
    int       opened;
    int       async;
    int       sent;
    volatile LONG aborted;
    HANDLE    doneEvent;
    volatile LONG asyncRunning;

    // 响应态
    DWORD     status;
    wchar_t*  statusText;
    wchar_t*  rawHeaders;
    unsigned char* body;
    DWORD     bodyLen;
    DWORD     bodyCap;
    wchar_t*  respText;
    void*     stream;         // IStream*, 懒建

    // b962-events: WithEvents 事件连接点
    void*     eventSink;      // Advise 进来的 sink（vtable sink vt[3..6] = 4 事件）
    DWORD     eventCookie;
    DWORD     nextCookie;
    WhCpc     cpc;
    WhCp      cp;
};

static const IDispatchVtbl g_whVtbl;
static const IConnectionPointContainerVtbl g_whCpcVtbl;
static const IConnectionPointVtbl g_whCpVtbl;

static void whFreeObj(WhObj* o);

static void whRelease(WhObj* o) {
    if (!o) return;
    if (InterlockedDecrement(&o->ref) <= 0) whFreeObj(o);
}
static ULONG whAddRef(WhObj* o) {
    if (!o) return 0;
    return (ULONG)InterlockedIncrement(&o->ref);
}

static wchar_t* whDup(const wchar_t* s) {
    if (!s) return NULL;
    size_t n = wcslen(s) + 1;
    wchar_t* d = (wchar_t*)malloc(n * sizeof(wchar_t));
    if (d) memcpy(d, s, n * sizeof(wchar_t));
    return d;
}
static void whSetStr(wchar_t** dst, const wchar_t* s) {
    wchar_t* d = whDup(s);
    free(*dst);
    *dst = d;
}

static void whInitOpts(WhObj* o) {
    for (int i = 0; i < WH_OPT_COUNT; i++) VariantInit(&o->opts[i]);
    o->opts[0].vt = VT_BSTR;
    o->opts[0].bstrVal = SysAllocString(L"Mozilla/5.0 (Windows NT 10.0; Win64; x64) WinHTTP/5.1");
    o->opts[1].vt = VT_BSTR; o->opts[1].bstrVal = SysAllocString(L"");
    o->opts[2].vt = VT_I4;  o->opts[2].lVal = 0;
    o->opts[3].vt = VT_BOOL; o->opts[3].boolVal = VARIANT_FALSE;
    o->opts[4].vt = VT_I4;  o->opts[4].lVal = 0;
    o->opts[5].vt = VT_I4;  o->opts[5].lVal = 0;
    o->opts[6].vt = VT_BOOL; o->opts[6].boolVal = VARIANT_TRUE;   // EnableRedirects
    o->opts[7].vt = VT_BOOL; o->opts[7].boolVal = VARIANT_FALSE;
    o->opts[8].vt = VT_BOOL; o->opts[8].boolVal = VARIANT_FALSE;
    o->opts[9].vt = VT_I4;  o->opts[9].lVal = (LONG)WH_TLS_MODERN; // TLS1.2|TLS1.3
    o->opts[10].vt = VT_BOOL; o->opts[10].boolVal = VARIANT_FALSE;
    o->opts[11].vt = VT_BOOL; o->opts[11].boolVal = VARIANT_FALSE;
    o->opts[12].vt = VT_BOOL; o->opts[12].boolVal = VARIANT_FALSE;
    o->opts[13].vt = VT_BOOL; o->opts[13].boolVal = VARIANT_FALSE;
    o->opts[14].vt = VT_I4;  o->opts[14].lVal = 10;               // MaxAutomaticRedirects
    o->opts[15].vt = VT_I4;  o->opts[15].lVal = 0;
    o->opts[16].vt = VT_I4;  o->opts[16].lVal = 0;
    o->opts[17].vt = VT_BOOL; o->opts[17].boolVal = VARIANT_TRUE;// EnableHttp1_1
    o->opts[18].vt = VT_BOOL; o->opts[18].boolVal = VARIANT_FALSE;
    o->opts[19].vt = VT_BOOL; o->opts[19].boolVal = VARIANT_FALSE;
}

static WhObj* whNewObj(void) {
    WhObj* o = (WhObj*)calloc(1, sizeof(WhObj));
    if (!o) return NULL;
    o->lpVtbl = &g_whVtbl;
    o->ref = 1;
    o->kind = WH_K_REQ;
    o->proxySetting = -1;
    o->autoLogonPolicy = -1;
    whInitOpts(o);
    o->doneEvent = CreateEventW(NULL, TRUE, TRUE, NULL);
    o->cpc.lpVtbl = &g_whCpcVtbl;
    o->cpc.owner = o;
    o->cp.lpVtbl = &g_whCpVtbl;
    o->cp.owner = o;
    return o;
}

static LONG whOptLong(const WhObj* o, int idx, LONG def) {
    if (idx < 0 || idx >= WH_OPT_COUNT) return def;
    const VARIANT* v = &o->opts[idx];
    if (v->vt == VT_I4) return v->lVal;
    if (v->vt == VT_BOOL) return v->boolVal ? 1 : 0;
    if (v->vt == VT_UI4) return (LONG)v->ulVal;
    if (v->vt == VT_I2) return v->iVal;
    if (v->vt == VT_UI2) return v->uiVal;
    if (v->vt == VT_I8) return (LONG)v->llVal;
    return def;
}

static int whOptBool(const WhObj* o, int idx, int def) {
    if (idx < 0 || idx >= WH_OPT_COUNT) return def;
    const VARIANT* v = &o->opts[idx];
    if (v->vt == VT_BOOL) return v->boolVal ? 1 : 0;
    if (v->vt == VT_I4) return v->lVal ? 1 : 0;
    return def;
}

// ---------------------------------------------------------------------------
// 关闭句柄 / 清响应
// ---------------------------------------------------------------------------
static void whFreeBody(WhObj* o) {
    free(o->body);
    o->body = NULL;
    o->bodyLen = 0;
    o->bodyCap = 0;
}
static void whFreeRespText(WhObj* o) {
    free(o->respText); o->respText = NULL;
}
static void whFreeResponse(WhObj* o) {
    whFreeBody(o);
    whFreeRespText(o);
    free(o->rawHeaders); o->rawHeaders = NULL;
    free(o->statusText); o->statusText = NULL;
    o->status = 0;
    if (o->stream) {
        IUnknown* unk = (IUnknown*)o->stream;
        unk->lpVtbl->Release(unk);
        o->stream = NULL;
    }
}
static void whCloseHandles(WhObj* o) {
    if (o->hRequest) { if (g_wh.CloseHandle) g_wh.CloseHandle(o->hRequest); o->hRequest = NULL; }
    if (o->hConnect) { if (g_wh.CloseHandle) g_wh.CloseHandle(o->hConnect); o->hConnect = NULL; }
    if (o->hSession) { if (g_wh.CloseHandle) g_wh.CloseHandle(o->hSession); o->hSession = NULL; }
    o->opened = 0;
    o->sent = 0;
}

static void whFreeObj(WhObj* o) {
    if (!o) return;
    whCloseHandles(o);
    whFreeResponse(o);
    free(o->reqHeaders);
    free(o->proxyServer);
    free(o->bypassList);
    free(o->userName);
    free(o->password);
    free(o->clientCert);
    for (int i = 0; i < WH_OPT_COUNT; i++) VariantClear(&o->opts[i]);
    if (o->eventSink) {
        IUnknown* u = (IUnknown*)o->eventSink;
        o->eventSink = NULL;
        u->lpVtbl->Release(u);
    }
    if (o->doneEvent) CloseHandle(o->doneEvent);
    free(o);
}

// ---------------------------------------------------------------------------
// VARIANT 小工具
// ---------------------------------------------------------------------------
static VARIANT* whArg(DISPPARAMS* dp, int i) {
    if (!dp || !dp->rgvarg) return NULL;
    int idx = (int)dp->cArgs - 1 - i;
    if (idx < 0 || idx >= (int)dp->cArgs) return NULL;
    return &dp->rgvarg[idx];
}

static BSTR whArgBstr(const VARIANT* a) {
    if (!a) return NULL;
    VARIANT v; VariantInit(&v);
    if (FAILED(VariantCopyInd(&v, (VARIANT*)a))) return NULL;
    BSTR out = NULL;
    if (v.vt == VT_BSTR) {
        out = SysAllocString(v.bstrVal ? v.bstrVal : L"");
    } else {
        VARIANT t; VariantInit(&t);
        /* 账: 目的档 BSTR 一律问 vb6_ComChangeType (check_variant_to_string_authority R1) */
        if (SUCCEEDED(vb6_ComChangeType(&t, &v, VT_BSTR))) out = t.bstrVal;
    }
    VariantClear(&v);
    return out;
}

static LONG whArgLong(const VARIANT* a, LONG def) {
    if (!a) return def;
    VARIANT v; VariantInit(&v);
    if (FAILED(VariantCopyInd(&v, (VARIANT*)a))) return def;
    LONG r = def;
    VARIANT t; VariantInit(&t);
    if (SUCCEEDED(VariantChangeType(&t, &v, 0, VT_I4))) r = t.lVal;
    VariantClear(&t);
    VariantClear(&v);
    return r;
}

static int whArgBool(const VARIANT* a, int def) {
    if (!a) return def;
    VARIANT v; VariantInit(&v);
    if (FAILED(VariantCopyInd(&v, (VARIANT*)a))) return def;
    int r = def;
    VARIANT t; VariantInit(&t);
    if (SUCCEEDED(VariantChangeType(&t, &v, 0, VT_BOOL))) r = t.boolVal ? 1 : 0;
    VariantClear(&t);
    VariantClear(&v);
    return r;
}

static void whSetBstr(VARIANT* r, const wchar_t* s) {
    if (!r) return;
    r->vt = VT_BSTR;
    r->bstrVal = SysAllocString(s ? s : L"");
}
static void whSetLong(VARIANT* r, LONG n) {
    if (!r) return;
    r->vt = VT_I4;
    r->lVal = n;
}
static void whSetBool(VARIANT* r, int b) {
    if (!r) return;
    r->vt = VT_BOOL;
    r->boolVal = b ? VARIANT_TRUE : VARIANT_FALSE;
}

// ---------------------------------------------------------------------------
// 现代 TLS 默认: 把 secure protocol 施加到 session（TLS1.3 不认就退 TLS1.2）
// ---------------------------------------------------------------------------
static void whApplyTls(WhObj* o, HINTERNET hSession) {
    if (!hSession || !g_wh.SetOption) return;
    LONG want = whOptLong(o, WH_OPT_SECURE_PROTOCOLS, (LONG)WH_TLS_MODERN);
    if (want == 0) want = (LONG)WH_TLS_MODERN;
    DWORD mask = (DWORD)want;
    if (g_wh.SetOption(hSession, WINHTTP_OPTION_SECURE_PROTOCOLS, &mask, sizeof(mask))) return;
    // TLS1.3 位在旧 winhttp.dll 上可能不被接受 —— 退到 TLS1.2 单档
    if (mask & WINHTTP_FLAG_SECURE_PROTOCOL_TLS1_3) {
        mask &= ~(DWORD)WINHTTP_FLAG_SECURE_PROTOCOL_TLS1_3;
        if (mask == 0) mask = WINHTTP_FLAG_SECURE_PROTOCOL_TLS1_2;
        g_wh.SetOption(hSession, WINHTTP_OPTION_SECURE_PROTOCOLS, &mask, sizeof(mask));
    }
}

// ---------------------------------------------------------------------------
// 响应读取
// ---------------------------------------------------------------------------
static void whQueryStatus(WhObj* o) {
    if (!o->hRequest) return;
    DWORD st = 0, len = sizeof(st);
    if (g_wh.QueryHeaders(o->hRequest,
                          WINHTTP_QUERY_STATUS_CODE | WINHTTP_QUERY_FLAG_NUMBER,
                          WINHTTP_HEADER_NAME_BY_INDEX, &st, &len,
                          WINHTTP_NO_HEADER_INDEX)) {
        o->status = st;
    }
    wchar_t tmp[512];
    len = sizeof(tmp);
    if (g_wh.QueryHeaders(o->hRequest, WINHTTP_QUERY_STATUS_TEXT,
                          WINHTTP_HEADER_NAME_BY_INDEX, tmp, &len,
                          WINHTTP_NO_HEADER_INDEX)) {
        tmp[(sizeof(tmp) / sizeof(tmp[0])) - 1] = 0;
        whSetStr(&o->statusText, tmp);
    }
}

static void whQueryRawHeaders(WhObj* o) {
    if (!o->hRequest) return;
    DWORD len = 0;
    g_wh.QueryHeaders(o->hRequest, WINHTTP_QUERY_RAW_HEADERS_CRLF,
                      WINHTTP_HEADER_NAME_BY_INDEX, NULL, &len,
                      WINHTTP_NO_HEADER_INDEX);
    if (len == 0) return;
    wchar_t* buf = (wchar_t*)calloc(len / sizeof(wchar_t) + 2, sizeof(wchar_t));
    if (!buf) return;
    if (g_wh.QueryHeaders(o->hRequest, WINHTTP_QUERY_RAW_HEADERS_CRLF,
                          WINHTTP_HEADER_NAME_BY_INDEX, buf, &len,
                          WINHTTP_NO_HEADER_INDEX)) {
        free(o->rawHeaders);
        o->rawHeaders = buf;
    } else {
        free(buf);
    }
}

static int whHeaderLookup(WhObj* o, const wchar_t* name, wchar_t** out) {
    if (!o->hRequest || !name || !out) return 0;
    DWORD len = 0;
    SetLastError(0);
    g_wh.QueryHeaders(o->hRequest, WINHTTP_QUERY_CUSTOM, name, NULL, &len,
                      WINHTTP_NO_HEADER_INDEX);
    if (len == 0) return 0;
    wchar_t* buf = (wchar_t*)calloc(len / sizeof(wchar_t) + 2, sizeof(wchar_t));
    if (!buf) return 0;
    if (g_wh.QueryHeaders(o->hRequest, WINHTTP_QUERY_CUSTOM, name, buf, &len,
                          WINHTTP_NO_HEADER_INDEX)) {
        *out = buf;
        return 1;
    }
    free(buf);
    return 0;
}

// b962-events: 触发 4 个事件（vtable sink: vt[3]=OnResponseStart / [4]=OnResponseDataAvailable /
// [5]=OnResponseFinished / [6]=OnError，与 cgen_com_events.cpp 生成的 vb6_vsink_<var>_vtable 顺序一致）
typedef HRESULT (__stdcall *WhSinkStart)(void*, int32_t, BSTR);
typedef HRESULT (__stdcall *WhSinkData)(void*, SAFEARRAY*);
typedef HRESULT (__stdcall *WhSinkFin)(void*);
typedef HRESULT (__stdcall *WhSinkErr)(void*, int32_t, BSTR);

static void whFireStart(WhObj* o, DWORD status, const wchar_t* contentType) {
    if (!o->eventSink) return;
    void** vt = *(void***)o->eventSink;
    if (!vt || !vt[3]) return;
    BSTR b = SysAllocString(contentType ? contentType : L"");
    ((WhSinkStart)vt[3])(o->eventSink, (int32_t)status, b);
    SysFreeString(b);
}
static void whFireData(WhObj* o, const unsigned char* data, DWORD len) {
    if (!o->eventSink) return;
    void** vt = *(void***)o->eventSink;
    if (!vt || !vt[4]) return;
    SAFEARRAY* sa = SafeArrayCreateVector(VT_UI1, 0, (ULONG)len);
    if (!sa) return;
    if (len) {
        void* p = NULL;
        if (SUCCEEDED(SafeArrayAccessData(sa, &p))) {
            memcpy(p, data, len);
            SafeArrayUnaccessData(sa);
        }
    }
    ((WhSinkData)vt[4])(o->eventSink, sa);
    SafeArrayDestroy(sa);
}
static void whFireFinished(WhObj* o) {
    if (!o->eventSink) return;
    void** vt = *(void***)o->eventSink;
    if (vt && vt[5]) ((WhSinkFin)vt[5])(o->eventSink);
}
static void whFireError(WhObj* o, int32_t num, const wchar_t* desc) {
    if (!o->eventSink) return;
    void** vt = *(void***)o->eventSink;
    if (!vt || !vt[6]) return;
    BSTR b = SysAllocString(desc ? desc : L"");
    ((WhSinkErr)vt[6])(o->eventSink, num, b);
    SysFreeString(b);
}
static void whFireErrorLast(WhObj* o) {
    if (!o->async || !o->eventSink) return;
    DWORD e = GetLastError();
    LONG hr = (LONG)HRESULT_FROM_WIN32(e);
    wchar_t desc[256];
    desc[0] = 0;
    DWORD n = FormatMessageW(FORMAT_MESSAGE_FROM_SYSTEM | FORMAT_MESSAGE_IGNORE_INSERTS,
                             NULL, e, 0, desc, 256, NULL);
    if (n) {
        while (n > 0 && (desc[n - 1] == L'\r' || desc[n - 1] == L'\n' || desc[n - 1] == L' ')) desc[--n] = 0;
    }
    whFireError(o, (int32_t)hr, desc);
}

static void whReadBody(WhObj* o) {
    if (!o->hRequest) return;
    for (;;) {
        DWORD avail = 0;
        if (!g_wh.QueryDataAvailable(o->hRequest, &avail)) break;
        if (avail == 0) break;
        if (o->bodyLen + avail > o->bodyCap) {
            DWORD ncap = o->bodyCap ? o->bodyCap : 4096;
            while (ncap < o->bodyLen + avail) ncap *= 2;
            unsigned char* nb = (unsigned char*)realloc(o->body, ncap);
            if (!nb) break;
            o->body = nb;
            o->bodyCap = ncap;
        }
        DWORD got = 0;
        if (!g_wh.ReadData(o->hRequest, o->body + o->bodyLen, avail, &got)) break;
        if (got == 0) break;
        if (o->async && o->eventSink) whFireData(o, o->body + o->bodyLen, got);
        o->bodyLen += got;
    }
}

// 读完之后: status/text/headers/body 一次抓齐
// b962-events: 只有 Async=True 才发事件（VB6 WinHttpRequest 语义）
static void whReadResponse(WhObj* o) {
    whFreeResponse(o);
    whQueryStatus(o);
    whQueryRawHeaders(o);
    if (o->async && o->eventSink) {
        wchar_t* ct = NULL;
        whHeaderLookup(o, L"Content-Type", &ct);
        whFireStart(o, o->status, ct ? ct : L"");
        free(ct);
    }
    whReadBody(o);
    if (o->async && o->eventSink) whFireFinished(o);
}

// ---------------------------------------------------------------------------
// 请求选项
// ---------------------------------------------------------------------------
// ---------------------------------------------------------------------------
// SetClientCertificate: 按 "LOCATION\STORE\SUBJECT" 从证书库取证书，供请求作客户端证书
// (crypt32.dll 动态装载，零 import lib)
// ---------------------------------------------------------------------------
typedef HCERTSTORE (WINAPI *WH_CERT_OPEN_STORE)(LPCSTR, DWORD, HCRYPTPROV_LEGACY, DWORD, const void*);
typedef PCCERT_CONTEXT (WINAPI *WH_CERT_FIND)(HCERTSTORE, DWORD, DWORD, DWORD, const void*, PCCERT_CONTEXT);
typedef BOOL (WINAPI *WH_CERT_CLOSE)(HCERTSTORE, DWORD);
typedef BOOL (WINAPI *WH_CERT_FREE)(PCCERT_CONTEXT);

static HMODULE g_cryptMod;
static WH_CERT_OPEN_STORE g_certOpenStore;
static WH_CERT_FIND g_certFind;
static WH_CERT_CLOSE g_certClose;
static WH_CERT_FREE g_certFree;

static int whLoadCrypt(void) {
    if (g_certOpenStore && g_certFind && g_certClose && g_certFree) return 1;
    HMODULE m = g_cryptMod ? g_cryptMod : LoadLibraryW(L"crypt32.dll");
    if (!m) return 0;
    g_cryptMod = m;
    g_certOpenStore = (WH_CERT_OPEN_STORE)GetProcAddress(m, "CertOpenStore");
    g_certFind = (WH_CERT_FIND)GetProcAddress(m, "CertFindCertificateInStore");
    g_certClose = (WH_CERT_CLOSE)GetProcAddress(m, "CertCloseStore");
    g_certFree = (WH_CERT_FREE)GetProcAddress(m, "CertFreeCertificateContext");
    return g_certOpenStore && g_certFind && g_certClose && g_certFree;
}

static void whApplyClientCert(WhObj* o) {
    if (!o->hRequest || !o->clientCert || !o->clientCert[0]) return;
    if (!whLoadCrypt()) return;
    wchar_t buf[512];
    wcsncpy(buf, o->clientCert, 511);
    buf[511] = 0;
    wchar_t* p1 = wcschr(buf, L'\\');
    if (!p1) return;
    *p1 = 0;
    wchar_t* loc = buf;
    wchar_t* p2 = wcschr(p1 + 1, L'\\');
    if (!p2) return;
    *p2 = 0;
    wchar_t* storeName = p1 + 1;
    wchar_t* subject = p2 + 1;
    if (!storeName[0] || !subject[0]) return;
    DWORD flags;
    if (_wcsicmp(loc, L"LOCAL_MACHINE") == 0) flags = CERT_SYSTEM_STORE_LOCAL_MACHINE;
    else if (_wcsicmp(loc, L"CURRENT_USER") == 0) flags = CERT_SYSTEM_STORE_CURRENT_USER;
    else return;
    HCERTSTORE hs = g_certOpenStore(CERT_STORE_PROV_SYSTEM_W, 0, 0, flags, storeName);
    if (!hs) return;
    PCCERT_CONTEXT cert = g_certFind(hs, X509_ASN_ENCODING | PKCS_7_ASN_ENCODING, 0,
                                     CERT_FIND_SUBJECT_STR_W, subject, NULL);
    if (cert) {
        g_wh.SetOption(o->hRequest, WINHTTP_OPTION_CLIENT_CERT_CONTEXT,
                       (LPVOID)cert, sizeof(CERT_CONTEXT));
        g_certFree(cert);
    }
    g_certClose(hs, 0);
}

static void whApplyRequestOptions(WhObj* o) {
    if (!o->hRequest) return;
    whApplyClientCert(o);
    // 4: SslErrorIgnoreFlags -> WINHTTP_OPTION_SECURITY_FLAGS
    DWORD sec = (DWORD)whOptLong(o, 4, 0);
    if (sec) g_wh.SetOption(o->hRequest, WINHTTP_OPTION_SECURITY_FLAGS, &sec, sizeof(sec));
    // 6 EnableRedirects / 12 EnableHttpsToHttpRedirects -> WINHTTP_OPTION_REDIRECT_POLICY
    DWORD policy;
    if (!whOptBool(o, 6, 1)) policy = WINHTTP_OPTION_REDIRECT_POLICY_NEVER;
    else if (whOptBool(o, 12, 0)) policy = WINHTTP_OPTION_REDIRECT_POLICY_ALWAYS;
    else policy = WINHTTP_OPTION_REDIRECT_POLICY_DISALLOW_HTTPS_TO_HTTP;
    g_wh.SetOption(o->hRequest, WINHTTP_OPTION_REDIRECT_POLICY, &policy, sizeof(policy));
    // 15/16: 响应头上限 / drain 尺寸
    DWORD v15 = (DWORD)whOptLong(o, 15, 0);
    if (v15) g_wh.SetOption(o->hRequest, WINHTTP_OPTION_MAX_RESPONSE_HEADER_SIZE, &v15, sizeof(v15));
    DWORD v16 = (DWORD)whOptLong(o, 16, 0);
    if (v16) g_wh.SetOption(o->hRequest, WINHTTP_OPTION_MAX_RESPONSE_DRAIN_SIZE, &v16, sizeof(v16));
    // 14: MaxAutomaticRedirects -> WINHTTP_OPTION_MAX_HTTP_AUTOMATIC_REDIRECTS
    {
        DWORD v14 = (DWORD)whOptLong(o, 14, 10);
        if (!v14) v14 = 10;
        g_wh.SetOption(o->hRequest, WINHTTP_OPTION_MAX_HTTP_AUTOMATIC_REDIRECTS, &v14, sizeof(v14));
    }
    // 17: EnableHttp1_1 (False -> 请求用 HTTP/1.0) -> WINHTTP_OPTION_HTTP_VERSION
    if (!whOptBool(o, 17, 1)) {
        HTTP_VERSION_INFO hvi;
        hvi.dwMajorVersion = 1;
        hvi.dwMinorVersion = 0;
        g_wh.SetOption(o->hRequest, WINHTTP_OPTION_HTTP_VERSION, &hvi, sizeof(hvi));
    }
    // 18: EnableCertificateRevocationCheck — 有对应选项才用（老 SDK 无此常量时跳过）
#ifdef WINHTTP_OPTION_ENABLE_CERT_REVOCATION_CHECK
    {
        DWORD rev = whOptBool(o, 18, 0) ? 1u : 0u;
        g_wh.SetOption(o->hRequest, WINHTTP_OPTION_ENABLE_CERT_REVOCATION_CHECK, &rev, sizeof(rev));
    }
#endif
}

// ---------------------------------------------------------------------------
// 发送管线（同步；异步线程也走这里）
// ---------------------------------------------------------------------------
static int whExecute(WhObj* o, const unsigned char* body, DWORD bodyLen) {
    if (!o->opened || !o->hRequest) return 0;
    whApplyRequestOptions(o);
    if (o->userName || o->password) {
        if (g_wh.SetCredentials) {
            DWORD scheme = WINHTTP_AUTH_SCHEME_BASIC | WINHTTP_AUTH_SCHEME_DIGEST
                         | WINHTTP_AUTH_SCHEME_NTLM | WINHTTP_AUTH_SCHEME_NEGOTIATE;
            g_wh.SetCredentials(o->hRequest, (DWORD)o->authTarget, scheme,
                                o->userName, o->password, NULL);
        }
    }
    const wchar_t* hdrs = (o->reqHeaders && o->reqHeaders[0]) ? o->reqHeaders : NULL;
    BOOL ok = g_wh.SendRequest(o->hRequest, hdrs, (DWORD)-1L,
                               (LPVOID)(body ? body : NULL), bodyLen, bodyLen, 0);
    if (!ok) { whFireErrorLast(o); return 0; }
    if (InterlockedCompareExchange(&o->aborted, 1, 1) == 1) return 0;
    if (!g_wh.ReceiveResponse(o->hRequest, NULL)) { whFireErrorLast(o); return 0; }
    whReadResponse(o);
    o->sent = 1;
    return 1;
}

typedef struct WhAsyncArg {
    WhObj* o;
    unsigned char* body;
    DWORD len;
} WhAsyncArg;

static DWORD WINAPI whAsyncProc(LPVOID p) {
    WhAsyncArg* a = (WhAsyncArg*)p;
    if (a && a->o) {
        whExecute(a->o, a->body, a->len);
        InterlockedExchange(&a->o->asyncRunning, 0);
        if (a->o->doneEvent) SetEvent(a->o->doneEvent);
        whRelease(a->o);
    }
    if (a) { free(a->body); free(a); }
    return 0;
}

// ---------------------------------------------------------------------------
// Open: 拆 URL -> WinHttpOpen -> Connect -> OpenRequest
// ---------------------------------------------------------------------------
static int whDoOpen(WhObj* o, const wchar_t* method, const wchar_t* url, int async) {
    if (!whLoad()) return 0;
    if (!method || !method[0]) method = L"GET";
    if (!url || !url[0]) return 0;
    whCloseHandles(o);
    whFreeResponse(o);
    free(o->reqHeaders);
    o->reqHeaders = NULL;
    o->async = async ? 1 : 0;
    o->sent = 0;
    InterlockedExchange(&o->aborted, 0);
    if (o->doneEvent) ResetEvent(o->doneEvent);

    // URL 成分
    wchar_t* methodCopy = whDup(method);
    wchar_t* urlCopy = whDup(url);
    if (!methodCopy || !urlCopy) { free(methodCopy); free(urlCopy); return 0; }

    URL_COMPONENTS uc;
    memset(&uc, 0, sizeof(uc));
    uc.dwStructSize = sizeof(uc);
    uc.dwSchemeLength = (DWORD)-1;
    uc.dwHostNameLength = (DWORD)-1;
    uc.dwUrlPathLength = (DWORD)-1;
    uc.dwExtraInfoLength = (DWORD)-1;
    if (!g_wh.CrackUrl(urlCopy, 0, 0, &uc)) {
        free(methodCopy); free(urlCopy);
        return 0;
    }
    // 严格模式（默认）不允许相对 URL / 非 http(s)
    if (uc.nScheme != INTERNET_SCHEME_HTTP && uc.nScheme != INTERNET_SCHEME_HTTPS) {
        free(methodCopy); free(urlCopy);
        return 0;
    }

    // host
    wchar_t* host = (wchar_t*)calloc(uc.dwHostNameLength + 1, sizeof(wchar_t));
    if (host && uc.lpszHostName && uc.dwHostNameLength) {
        wmemcpy(host, uc.lpszHostName, uc.dwHostNameLength);
        host[uc.dwHostNameLength] = 0;
    }

    // path + query
    DWORD pathLen = uc.dwUrlPathLength + uc.dwExtraInfoLength;
    wchar_t* path = (wchar_t*)calloc(pathLen + 2, sizeof(wchar_t));
    if (path) {
        DWORD at = 0;
        if (uc.lpszUrlPath && uc.dwUrlPathLength) {
            wmemcpy(path, uc.lpszUrlPath, uc.dwUrlPathLength);
            at = uc.dwUrlPathLength;
        }
        if (uc.lpszExtraInfo && uc.dwExtraInfoLength) {
            wmemcpy(path + at, uc.lpszExtraInfo, uc.dwExtraInfoLength);
            at += uc.dwExtraInfoLength;
        }
        path[at] = 0;
        if (at == 0) wcscpy(path, L"/");
    }

    const wchar_t* ua = (o->opts[0].vt == VT_BSTR && o->opts[0].bstrVal) ? o->opts[0].bstrVal
                                                                        : L"WinHTTP/5.1";
    DWORD accessType = WINHTTP_ACCESS_TYPE_AUTOMATIC_PROXY;
    LPCWSTR proxyName = NULL, proxyBypass = NULL;
    if (o->proxySetting == 1) {            // ProxyDirect
        accessType = WINHTTP_ACCESS_TYPE_NO_PROXY;
    } else if (o->proxySetting == 2) {     // ProxyLocalProxy
        accessType = WINHTTP_ACCESS_TYPE_NAMED_PROXY;
        proxyName = o->proxyServer;
        proxyBypass = o->bypassList;
    } else if (o->proxySetting == 0) {     // ProxyPreconfig
        accessType = WINHTTP_ACCESS_TYPE_DEFAULT_PROXY;
    }

    HINTERNET hs = g_wh.Open(ua, accessType, proxyName, proxyBypass, 0);
    if (!hs) { // AUTOMATIC_PROXY 在极老系统上可能不支持
        hs = g_wh.Open(ua, WINHTTP_ACCESS_TYPE_DEFAULT_PROXY, proxyName, proxyBypass, 0);
    }
    if (!hs) { free(host); free(path); free(methodCopy); free(urlCopy); return 0; }
    o->hSession = hs;

    // 现代 TLS 默认 + 超时 + autologon
    whApplyTls(o, hs);
    // 18: EnableCertificateRevocationCheck -> WINHTTP_OPTION_DISABLE_FEATURE | WINHTTP_ENABLE_SSL_REVOCATION
    if (whOptBool(o, 18, 0) && g_wh.SetOption) {
        DWORD rev = WINHTTP_ENABLE_SSL_REVOCATION;
        g_wh.SetOption(hs, WINHTTP_OPTION_DISABLE_FEATURE, &rev, sizeof(rev));
    }
    if (o->timeoutsSet && g_wh.SetTimeouts) {
        g_wh.SetTimeouts(hs, o->tmoResolve, o->tmoConnect, o->tmoSend, o->tmoReceive);
    }
    if (o->autoLogonPolicy >= 0 && g_wh.SetOption) {
        DWORD lvl = WINHTTP_AUTOLOGON_SECURITY_LEVEL_MEDIUM;
        if (o->autoLogonPolicy == 0) lvl = WINHTTP_AUTOLOGON_SECURITY_LEVEL_LOW;
        else if (o->autoLogonPolicy == 2) lvl = WINHTTP_AUTOLOGON_SECURITY_LEVEL_HIGH;
        g_wh.SetOption(hs, WINHTTP_OPTION_AUTOLOGON_POLICY, &lvl, sizeof(lvl));
    }

    HINTERNET hc = g_wh.Connect(hs, host, uc.nPort ? uc.nPort : 0, 0);
    if (!hc) { free(host); free(path); free(methodCopy); free(urlCopy); return 0; }
    o->hConnect = hc;

    DWORD flags = (uc.nScheme == INTERNET_SCHEME_HTTPS) ? WINHTTP_FLAG_SECURE : 0;
    HINTERNET hr = g_wh.OpenRequest(hc, methodCopy, path, NULL, WINHTTP_NO_REFERER,
                                    WINHTTP_DEFAULT_ACCEPT_TYPES, flags);
    if (!hr) { free(host); free(path); free(methodCopy); free(urlCopy); return 0; }
    o->hRequest = hr;
    o->opened = 1;

    // Option(1) URL 反映当前 URL
    VariantClear(&o->opts[1]);
    o->opts[1].vt = VT_BSTR;
    o->opts[1].bstrVal = SysAllocString(url);

    free(host); free(path); free(methodCopy); free(urlCopy);
    return 1;
}

// ---------------------------------------------------------------------------
// 响应文本解码（charset 来自 Content-Type，缺省 ANSI）
// ---------------------------------------------------------------------------
static int whCharsetIsUtf8(const wchar_t* ct) {
    if (!ct) return 0;
    const wchar_t* p = wcsstr(ct, L"charset");
    if (!p) return 0;
    p = wcschr(p, L'=');
    if (!p) return 0;
    p++;
    while (*p == L' ' || *p == L'"') p++;
    if (_wcsnicmp(p, L"utf-8", 5) == 0 || _wcsnicmp(p, L"utf8", 4) == 0) return 1;
    return 0;
}
static int whCharsetIsUtf16(const wchar_t* ct) {
    if (!ct) return 0;
    const wchar_t* p = wcsstr(ct, L"charset");
    if (!p) return 0;
    p = wcschr(p, L'=');
    if (!p) return 0;
    p++;
    while (*p == L' ' || *p == L'"') p++;
    return _wcsnicmp(p, L"utf-16", 6) == 0 || _wcsnicmp(p, L"unicode", 7) == 0
        || _wcsnicmp(p, L"ucs-2", 5) == 0;
}

static wchar_t* whDecodeBody(WhObj* o) {
    if (!o->body || o->bodyLen == 0) return whDup(L"");
    wchar_t* ct = NULL;
    whHeaderLookup(o, L"Content-Type", &ct);
    if (whCharsetIsUtf16(ct)) {
        size_t n = o->bodyLen / 2;
        wchar_t* w = (wchar_t*)calloc(n + 1, sizeof(wchar_t));
        if (w) { memcpy(w, o->body, n * sizeof(wchar_t)); w[n] = 0; }
        free(ct);
        return w;
    }
    UINT cp = whCharsetIsUtf8(ct) ? CP_UTF8 : CP_ACP;
    free(ct);
    int n = MultiByteToWideChar(cp, 0, (const char*)o->body, (int)o->bodyLen, NULL, 0);
    if (n <= 0) {
        cp = CP_ACP;
        n = MultiByteToWideChar(cp, 0, (const char*)o->body, (int)o->bodyLen, NULL, 0);
    }
    if (n <= 0) return whDup(L"");
    wchar_t* w = (wchar_t*)calloc((size_t)n + 1, sizeof(wchar_t));
    if (w) MultiByteToWideChar(cp, 0, (const char*)o->body, (int)o->bodyLen, w, n);
    return w;
}

// ---------------------------------------------------------------------------
// 方法实现
// ---------------------------------------------------------------------------
static void whAppendHeader(WhObj* o, const wchar_t* name, const wchar_t* value) {
    if (!name || !name[0]) return;
    if (!value) value = L"";
    size_t n1 = wcslen(name), n2 = wcslen(value);
    size_t old = o->reqHeaders ? wcslen(o->reqHeaders) : 0;
    wchar_t* nb = (wchar_t*)realloc(o->reqHeaders, (old + n1 + n2 + 5) * sizeof(wchar_t));
    if (!nb) return;
    o->reqHeaders = nb;
    wmemcpy(nb + old, name, n1);
    nb[old + n1] = L':';
    nb[old + n1 + 1] = L' ';
    wmemcpy(nb + old + n1 + 2, value, n2);
    nb[old + n1 + 2 + n2] = L'\r';
    nb[old + n1 + 3 + n2] = L'\n';
    nb[old + n1 + 4 + n2] = 0;
}

// Send 的 Body: String(UTF-8) / Byte() / 其他转 BSTR
static unsigned char* whPackBody(const VARIANT* v, DWORD* outLen) {
    *outLen = 0;
    if (!v) return NULL;
    VARIANT cv; VariantInit(&cv);
    if (FAILED(VariantCopyInd(&cv, (VARIANT*)v))) return NULL;
    unsigned char* data = NULL;
    if (cv.vt == VT_EMPTY || cv.vt == VT_NULL) {
        VariantClear(&cv);
        return NULL;
    }
    if (cv.vt == (VT_ARRAY | VT_UI1)) {
        SAFEARRAY* sa = cv.parray;
        if (sa) {
            LONG lo = 0, hi = -1;
            SafeArrayGetLBound(sa, 1, &lo);
            SafeArrayGetUBound(sa, 1, &hi);
            LONG cnt = (hi >= lo) ? (hi - lo + 1) : 0;
            if (cnt > 0) {
                void* p = NULL;
                if (SUCCEEDED(SafeArrayAccessData(sa, &p))) {
                    data = (unsigned char*)malloc((size_t)cnt);
                    if (data) { memcpy(data, p, (size_t)cnt); *outLen = (DWORD)cnt; }
                    SafeArrayUnaccessData(sa);
                }
            }
        }
        VariantClear(&cv);
        return data;
    }
    if (cv.vt == VT_BSTR) {
        const wchar_t* s = cv.bstrVal ? cv.bstrVal : L"";
        int need = WideCharToMultiByte(CP_UTF8, 0, s, -1, NULL, 0, NULL, NULL);
        if (need > 0) {
            data = (unsigned char*)malloc((size_t)need);
            if (data) {
                int got = WideCharToMultiByte(CP_UTF8, 0, s, -1, (char*)data, need, NULL, NULL);
                *outLen = (got > 0) ? (DWORD)(got - 1) : 0;
            }
        }
        VariantClear(&cv);
        return data;
    }
    {
        VARIANT t; VariantInit(&t);
        if (SUCCEEDED(vb6_ComChangeType(&t, &cv, VT_BSTR))) {
            const wchar_t* s = t.bstrVal ? t.bstrVal : L"";
            int need = WideCharToMultiByte(CP_UTF8, 0, s, -1, NULL, 0, NULL, NULL);
            if (need > 0) {
                data = (unsigned char*)malloc((size_t)need);
                if (data) {
                    int got = WideCharToMultiByte(CP_UTF8, 0, s, -1, (char*)data, need, NULL, NULL);
                    *outLen = (got > 0) ? (DWORD)(got - 1) : 0;
                }
            }
            VariantClear(&t);
        }
    }
    VariantClear(&cv);
    return data;
}

// ---------------------------------------------------------------------------
// IDispatch
// ---------------------------------------------------------------------------
static const wchar_t* const kWhNames[] = {
    L"Open",                 // 1
    L"SetRequestHeader",     // 2
    L"GetResponseHeader",    // 3
    L"GetAllResponseHeaders",// 4
    L"Send",                 // 5
    L"Option",               // 6
    L"Status",               // 7
    L"StatusText",           // 8
    L"ResponseText",         // 9
    L"ResponseBody",         // 10
    L"ResponseStream",       // 11
    L"Abort",                // 12
    L"SetProxy",             // 13
    L"SetCredentials",       // 14
    L"WaitForResponse",      // 15
    L"SetTimeouts",          // 16
    L"SetClientCertificate", // 17
    L"SetAutoLogonPolicy"    // 18
};

static HRESULT STDMETHODCALLTYPE wh_QI(IUnknown* This, REFIID riid, void** ppv) {
    WhObj* o = (WhObj*)This;
    if (!ppv) return E_POINTER;
    if (IsEqualIID(riid, &IID_WhCpc)) { *ppv = &o->cpc; return S_OK; }
    if (IsEqualIID(riid, &IID_WhCp))  { *ppv = &o->cp;  return S_OK; }
    *ppv = This;
    whAddRef(o);
    return S_OK;
}
static ULONG STDMETHODCALLTYPE wh_AddRefFn(IUnknown* This) {
    return whAddRef((WhObj*)This);
}
static ULONG STDMETHODCALLTYPE wh_ReleaseFn(IUnknown* This) {
    WhObj* o = (WhObj*)This;
    if (!o) return 0;
    if (InterlockedDecrement(&o->ref) <= 0) { whFreeObj(o); return 0; }
    return (ULONG)o->ref;
}
static HRESULT STDMETHODCALLTYPE wh_GetTypeInfoCount(IDispatch* This, UINT* p) {
    (void)This;
    if (p) *p = 0;
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE wh_GetTypeInfo(IDispatch* This, UINT i, LCID l, ITypeInfo** p) {
    (void)This; (void)i; (void)l;
    if (p) *p = NULL;
    return E_NOTIMPL;
}
static HRESULT STDMETHODCALLTYPE wh_GetIDsOfNames(IDispatch* This, REFIID riid, LPOLESTR* names,
                                                    UINT cNames, LCID lcid, DISPID* dispids) {
    (void)This; (void)riid; (void)lcid;
    if (!names || !dispids) return E_POINTER;
    for (UINT i = 0; i < cNames; i++) {
        DISPID d = DISPID_UNKNOWN;
        if (names[i]) {
            for (int k = 0; k < (int)(sizeof(kWhNames) / sizeof(kWhNames[0])); k++) {
                if (_wcsicmp(names[i], kWhNames[k]) == 0) { d = (DISPID)(k + 1); break; }
            }
        }
        dispids[i] = d;
    }
    return S_OK;
}

static HRESULT whInvokeOption(WhObj* o, WORD flags, DISPPARAMS* dp, VARIANT* result) {
    if (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) {
        // rgvarg[0] = 新值, rgvarg[1] = 下标
        if (!dp || dp->cArgs < 2) return E_INVALIDARG;
        VARIANT* vVal = &dp->rgvarg[0];
        LONG idx = whArgLong(&dp->rgvarg[1], -1);
        if (idx < 0 || idx >= WH_OPT_COUNT) return E_INVALIDARG;
        if (idx == WH_OPT_SECURE_PROTOCOLS) {
            LONG mask = whArgLong(vVal, (LONG)WH_TLS_MODERN);
            if (mask == 0) mask = (LONG)WH_TLS_MODERN;
            VariantClear(&o->opts[idx]);
            o->opts[idx].vt = VT_I4;
            o->opts[idx].lVal = mask;
            if (o->hSession) whApplyTls(o, o->hSession);
            return S_OK;
        }
        VariantClear(&o->opts[idx]);
        VariantInit(&o->opts[idx]);
        return VariantCopy(&o->opts[idx], vVal);
    }
    if (!dp || dp->cArgs < 1) return E_INVALIDARG;
    LONG idx = whArgLong(&dp->rgvarg[0], -1);
    if (idx < 0 || idx >= WH_OPT_COUNT) return E_INVALIDARG;
    if (result) VariantCopy(result, &o->opts[idx]);
    return S_OK;
}

static HRESULT whBuildBodyVariant(WhObj* o, VARIANT* result) {
    if (!result) return S_OK;
    SAFEARRAY* sa = SafeArrayCreateVector(VT_UI1, 0, o->bodyLen);
    if (!sa) return E_OUTOFMEMORY;
    if (o->bodyLen) {
        void* p = NULL;
        if (SUCCEEDED(SafeArrayAccessData(sa, &p))) {
            memcpy(p, o->body, o->bodyLen);
            SafeArrayUnaccessData(sa);
        }
    }
    result->vt = VT_ARRAY | VT_UI1;
    result->parray = sa;
    return S_OK;
}

static HRESULT whInvokeStream(WhObj* o, VARIANT* result) {
    if (!result) return S_OK;
    // 懒建 IStream：把 body 灌进一个 HGLOBAL 流
    if (!o->stream) {
        IStream* st = NULL;
        if (SUCCEEDED(CreateStreamOnHGlobal(NULL, TRUE, &st)) && st) {
            if (o->bodyLen) {
                ULONG wr = 0;
                st->lpVtbl->Write(st, o->body, o->bodyLen, &wr);
            }
            LARGE_INTEGER zero; zero.QuadPart = 0;
            st->lpVtbl->Seek(st, zero, STREAM_SEEK_SET, NULL);
            o->stream = st;
        }
    }
    if (!o->stream) return E_FAIL;
    IUnknown* unk = (IUnknown*)o->stream;
    unk->lpVtbl->AddRef(unk);
    result->vt = VT_UNKNOWN;
    result->punkVal = unk;
    return S_OK;
}

static HRESULT STDMETHODCALLTYPE wh_Invoke(IDispatch* This, DISPID id, REFIID riid, LCID lcid,
                                            WORD flags, DISPPARAMS* dp, VARIANT* result,
                                            EXCEPINFO* excep, UINT* argErr) {
    (void)riid; (void)lcid; (void)excep; (void)argErr;
    WhObj* o = (WhObj*)This;
    if (!o) return E_POINTER;
    if (result) VariantInit(result);
    int argc = dp ? (int)dp->cArgs : 0;

    switch (id) {
    case 1: { // Open(Method, Url, [Async])
        if (argc < 2) return DISP_E_BADPARAMCOUNT;
        BSTR m = whArgBstr(whArg(dp, 0));
        BSTR u = whArgBstr(whArg(dp, 1));
        int async = (argc >= 3) ? whArgBool(whArg(dp, 2), 0) : 0;
        int ok = whDoOpen(o, m ? m : L"GET", u, async);
        SysFreeString(m);
        SysFreeString(u);
        return ok ? S_OK : E_FAIL;
    }
    case 2: { // SetRequestHeader(Header, Value)
        if (argc < 2) return DISP_E_BADPARAMCOUNT;
        BSTR h = whArgBstr(whArg(dp, 0));
        BSTR v = whArgBstr(whArg(dp, 1));
        whAppendHeader(o, h, v);
        SysFreeString(h);
        SysFreeString(v);
        return S_OK;
    }
    case 3: { // GetResponseHeader(Header) -> String
        if (argc < 1) return DISP_E_BADPARAMCOUNT;
        BSTR h = whArgBstr(whArg(dp, 0));
        wchar_t* val = NULL;
        if (h && whHeaderLookup(o, h, &val)) {
            whSetBstr(result, val);
            free(val);
        } else {
            whSetBstr(result, L"");
        }
        SysFreeString(h);
        return S_OK;
    }
    case 4: { // GetAllResponseHeaders() -> String
        whSetBstr(result, o->rawHeaders ? o->rawHeaders : L"");
        return S_OK;
    }
    case 5: { // Send([Body])
        if (!o->opened) return E_UNEXPECTED;
        DWORD blen = 0;
        unsigned char* body = (argc >= 1 && dp) ? whPackBody(whArg(dp, 0), &blen) : NULL;
        if (o->async) {
            if (o->doneEvent) ResetEvent(o->doneEvent);
            WhAsyncArg* a = (WhAsyncArg*)calloc(1, sizeof(WhAsyncArg));
            if (!a) { free(body); return E_OUTOFMEMORY; }
            a->o = o; whAddRef(o);
            a->body = body; a->len = blen;
            InterlockedExchange(&o->asyncRunning, 1);
            HANDLE th = CreateThread(NULL, 0, whAsyncProc, a, 0, NULL);
            if (!th) {
                InterlockedExchange(&o->asyncRunning, 0);
                whRelease(o);
                free(body); free(a);
                return E_FAIL;
            }
            CloseHandle(th);
            return S_OK;
        }
        int ok = whExecute(o, body, blen);
        free(body);
        return ok ? S_OK : E_FAIL;
    }
    case 6: // Option(idx)
        return whInvokeOption(o, flags, dp, result);
    case 7: whSetLong(result, (LONG)o->status); return S_OK;
    case 8: whSetBstr(result, o->statusText ? o->statusText : L""); return S_OK;
    case 9: // ResponseText
        if (!o->respText) o->respText = whDecodeBody(o);
        whSetBstr(result, o->respText ? o->respText : L"");
        return S_OK;
    case 10: return whBuildBodyVariant(o, result);
    case 11: return whInvokeStream(o, result);
    case 12: { // Abort()
        InterlockedExchange(&o->aborted, 1);
        if (o->hRequest && g_wh.CloseHandle) {
            // 异步在途时关句柄把阻塞调用打断
            if (InterlockedCompareExchange(&o->asyncRunning, 1, 1) == 1) {
                g_wh.CloseHandle(o->hRequest);
                o->hRequest = NULL;
            }
        }
        return S_OK;
    }
    case 13: { // SetProxy(ProxySetting, [ProxyServer], [BypassList])
        if (argc < 1) return DISP_E_BADPARAMCOUNT;
        o->proxySetting = (int)whArgLong(whArg(dp, 0), 0);
        if (argc >= 2) { BSTR b = whArgBstr(whArg(dp, 1)); if (b) { whSetStr(&o->proxyServer, b); SysFreeString(b); } }
        if (argc >= 3) { BSTR b = whArgBstr(whArg(dp, 2)); if (b) { whSetStr(&o->bypassList, b); SysFreeString(b); } }
        return S_OK;
    }
    case 14: { // SetCredentials(UserName, Password, Flags)
        if (argc >= 1) { BSTR b = whArgBstr(whArg(dp, 0)); if (b) { whSetStr(&o->userName, b); SysFreeString(b); } }
        if (argc >= 2) { BSTR b = whArgBstr(whArg(dp, 1)); if (b) { whSetStr(&o->password, b); SysFreeString(b); } }
        if (argc >= 3) o->authTarget = whArgLong(whArg(dp, 2), 0);
        return S_OK;
    }
    case 15: { // WaitForResponse([Timeout])
        if (!o->async) { whSetBool(result, o->sent ? 1 : 0); return S_OK; }
        LONG tmo = (argc >= 1) ? whArgLong(whArg(dp, 0), -1) : -1;
        DWORD waitMs = (tmo > 0) ? (DWORD)tmo * 1000u : INFINITE;
        DWORD wr = o->doneEvent ? WaitForSingleObject(o->doneEvent, waitMs) : WAIT_FAILED;
        whSetBool(result, wr == WAIT_OBJECT_0 ? 1 : 0);
        return S_OK;
    }
    case 16: { // SetTimeouts(Resolve, Connect, Send, Receive)
        if (argc < 4) return DISP_E_BADPARAMCOUNT;
        o->tmoResolve = (int)whArgLong(whArg(dp, 0), 0);
        o->tmoConnect = (int)whArgLong(whArg(dp, 1), 60000);
        o->tmoSend    = (int)whArgLong(whArg(dp, 2), 30000);
        o->tmoReceive = (int)whArgLong(whArg(dp, 3), 30000);
        o->timeoutsSet = TRUE;
        if (o->hSession && g_wh.SetTimeouts) {
            g_wh.SetTimeouts(o->hSession, o->tmoResolve, o->tmoConnect,
                             o->tmoSend, o->tmoReceive);
        }
        return S_OK;
    }
    case 17: { // SetClientCertificate(ClientCertificate)
        if (argc >= 1) { BSTR b = whArgBstr(whArg(dp, 0)); if (b) { whSetStr(&o->clientCert, b); SysFreeString(b); } }
        return S_OK;
    }
    case 18: { // SetAutoLogonPolicy(AutoLogonPolicy)
        if (argc >= 1) {
            o->autoLogonPolicy = whArgLong(whArg(dp, 0), 1);
            if (o->hSession && g_wh.SetOption) {
                DWORD lvl = WINHTTP_AUTOLOGON_SECURITY_LEVEL_MEDIUM;
                if (o->autoLogonPolicy == 0) lvl = WINHTTP_AUTOLOGON_SECURITY_LEVEL_LOW;
                else if (o->autoLogonPolicy == 2) lvl = WINHTTP_AUTOLOGON_SECURITY_LEVEL_HIGH;
                g_wh.SetOption(o->hSession, WINHTTP_OPTION_AUTOLOGON_POLICY, &lvl, sizeof(lvl));
            }
        }
        return S_OK;
    }
    default:
        return DISP_E_MEMBERNOTFOUND;
    }
}

// ---------------------------------------------------------------------------
// b962-events: 事件连接点实现（IConnectionPointContainer + IConnectionPoint）
// ---------------------------------------------------------------------------
static HRESULT STDMETHODCALLTYPE whCpc_QI(IUnknown* This, REFIID riid, void** ppv) {
    if (!ppv) return E_POINTER;
    if (IsEqualIID(riid, &IID_WhCpc) || IsEqualIID(riid, &IID_IUnknown)) {
        *ppv = This;
        return S_OK;
    }
    *ppv = NULL;
    return E_NOINTERFACE;
}
static ULONG STDMETHODCALLTYPE whCpc_AddRef(IUnknown* This) { (void)This; return 1; }
static ULONG STDMETHODCALLTYPE whCpc_Release(IUnknown* This) { (void)This; return 1; }
static HRESULT STDMETHODCALLTYPE whCpc_EnumConnectionPoints(IConnectionPointContainer* This, IEnumConnectionPoints** pp) {
    (void)This;
    if (pp) *pp = NULL;
    return E_NOTIMPL;
}
static HRESULT STDMETHODCALLTYPE whCpc_FindConnectionPoint(IConnectionPointContainer* This, REFIID riid, IConnectionPoint** ppCP) {
    WhCpc* c = (WhCpc*)This;
    if (!ppCP) return E_POINTER;
    *ppCP = NULL;
    if (!c || !c->owner) return E_FAIL;
    if (!IsEqualIID(riid, &IID_WhEvt)) return CONNECT_E_NOCONNECTION;
    *ppCP = (IConnectionPoint*)&c->owner->cp;
    return S_OK;
}
static const IConnectionPointContainerVtbl g_whCpcVtbl = {
    (HRESULT (STDMETHODCALLTYPE*)(IUnknown*, REFIID, void**))whCpc_QI,
    (ULONG (STDMETHODCALLTYPE*)(IUnknown*))whCpc_AddRef,
    (ULONG (STDMETHODCALLTYPE*)(IUnknown*))whCpc_Release,
    whCpc_EnumConnectionPoints,
    whCpc_FindConnectionPoint
};

static HRESULT STDMETHODCALLTYPE whCp_QI(IUnknown* This, REFIID riid, void** ppv) {
    if (!ppv) return E_POINTER;
    if (IsEqualIID(riid, &IID_WhCp) || IsEqualIID(riid, &IID_IUnknown)) {
        *ppv = This;
        return S_OK;
    }
    *ppv = NULL;
    return E_NOINTERFACE;
}
static ULONG STDMETHODCALLTYPE whCp_AddRef(IUnknown* This) { (void)This; return 1; }
static ULONG STDMETHODCALLTYPE whCp_Release(IUnknown* This) { (void)This; return 1; }
static HRESULT STDMETHODCALLTYPE whCp_GetConnectionInterface(IConnectionPoint* This, IID* pIID) {
    (void)This;
    if (!pIID) return E_POINTER;
    *pIID = IID_WhEvt;
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE whCp_GetConnectionPointContainer(IConnectionPoint* This, IConnectionPointContainer** ppCPC) {
    WhCp* c = (WhCp*)This;
    if (!ppCPC) return E_POINTER;
    *ppCPC = (c && c->owner) ? &c->owner->cpc : NULL;
    return (c && c->owner) ? S_OK : E_FAIL;
}
static HRESULT STDMETHODCALLTYPE whCp_Advise(IConnectionPoint* This, IUnknown* sink, DWORD* cookie) {
    WhCp* c = (WhCp*)This;
    WhObj* o = c ? c->owner : NULL;
    if (!o || !sink || !cookie) return E_POINTER;
    if (o->eventSink) {
        IUnknown* old = (IUnknown*)o->eventSink;
        o->eventSink = NULL;
        o->eventCookie = 0;
        old->lpVtbl->Release(old);
    }
    o->eventSink = sink;
    sink->lpVtbl->AddRef(sink);
    DWORD n = ++o->nextCookie;
    if (!n) n = ++o->nextCookie;
    if (!n) n = 1;
    o->eventCookie = n;
    *cookie = n;
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE whCp_Unadvise(IConnectionPoint* This, DWORD cookie) {
    WhCp* c = (WhCp*)This;
    WhObj* o = c ? c->owner : NULL;
    if (!o) return E_POINTER;
    if (!o->eventSink || cookie != o->eventCookie) return CONNECT_E_NOCONNECTION;
    IUnknown* old = (IUnknown*)o->eventSink;
    o->eventSink = NULL;
    o->eventCookie = 0;
    old->lpVtbl->Release(old);
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE whCp_EnumConnections(IConnectionPoint* This, IEnumConnections** pp) {
    (void)This;
    if (pp) *pp = NULL;
    return E_NOTIMPL;
}
static const IConnectionPointVtbl g_whCpVtbl = {
    (HRESULT (STDMETHODCALLTYPE*)(IUnknown*, REFIID, void**))whCp_QI,
    (ULONG (STDMETHODCALLTYPE*)(IUnknown*))whCp_AddRef,
    (ULONG (STDMETHODCALLTYPE*)(IUnknown*))whCp_Release,
    whCp_GetConnectionInterface,
    whCp_GetConnectionPointContainer,
    whCp_Advise,
    whCp_Unadvise,
    whCp_EnumConnections
};

static const IDispatchVtbl g_whVtbl = {
    (HRESULT (STDMETHODCALLTYPE*)(IUnknown*, REFIID, void**))wh_QI,
    (ULONG (STDMETHODCALLTYPE*)(IUnknown*))wh_AddRefFn,
    (ULONG (STDMETHODCALLTYPE*)(IUnknown*))wh_ReleaseFn,
    wh_GetTypeInfoCount,
    wh_GetTypeInfo,
    wh_GetIDsOfNames,
    wh_Invoke
};

// ---------------------------------------------------------------------------
// Public API（vb6com.c 的两条建对象出口接线用）
// ---------------------------------------------------------------------------
int32_t vb6_WinHttp_IsProgramId(const wchar_t* progId) {
    if (!progId) return 0;
    if (_wcsicmp(progId, L"WinHttp.WinHttpRequest.5.1") == 0) return 1;
    if (_wcsicmp(progId, L"WinHttp.WinHttpRequest") == 0) return 1;
    if (_wcsicmp(progId, L"WinHttpRequest") == 0) return 1;
    return 0;
}

void* vb6_WinHttp_NewFromProgId(const wchar_t* progId) {
    if (!vb6_WinHttp_IsProgramId(progId)) return NULL;
    if (!whLoad()) return NULL;
    WhObj* o = whNewObj();
    if (!o) return NULL;
    // TypeName 记 "WinHttpRequest"（不能带 ".5.1"，见 vb6_ComRememberProgID 取最后一段）
    vb6_ComRememberProgID(o, L"WinHttp.WinHttpRequest");
    return o;
}

int32_t vb6_WinHttp_IsClsid(const wchar_t* clsidStr) {
    if (!clsidStr) return 0;
    return _wcsicmp(clsidStr, L"{2087C2F4-2CEF-4953-A8AB-66779B670495}") == 0 ? 1 : 0;
}

void* vb6_WinHttp_NewFromClsid(const wchar_t* clsidStr, const wchar_t* className) {
    int hit = vb6_WinHttp_IsClsid(clsidStr);
    if (!hit && className && _wcsicmp(className, L"WinHttpRequest") == 0) hit = 1;
    if (!hit) return NULL;
    return vb6_WinHttp_NewFromProgId(L"WinHttp.WinHttpRequest.5.1");
}
