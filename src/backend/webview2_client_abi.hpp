#pragma once

#include <cstdint>
#include <string>

// Raw WebView2 ABI contract generated from Microsoft's WebView2.idl.
// The companion VBWebView2Impl.tlb keeps the same slots, but its signatures
// are VB6-friendly projections (Long for pointers, split RECT/POINT helpers).
// Codegen must call through these raw signatures, never through the projected
// ones.
struct WebView2RawParam {
    uint8_t dir;              // 1=in, 2=out, 4=retval, 8=optional
    const char* type;         // normalized IDL type
};

struct WebView2RawMethod {
    int32_t slot;             // absolute IUnknown vtable index
    uint8_t kind;             // 0=method, 1=propget, 2=propput, 3=propputref
    const char* name;
    uint16_t nparams;
    const WebView2RawParam* params;
};

struct WebView2RawIface {
    const char* iid;
    const char* name;
    int16_t base;
    int16_t base_total;
    uint16_t nlocal;
    const WebView2RawMethod* local;
};

namespace vb6c3 {
bool webView2RawIidKnown(const std::string& iid);
const WebView2RawMethod* webView2RawMethodForIidSlot(const std::string& iid, int32_t slot);
int webView2RawParamCount(const WebView2RawMethod* method);
} // namespace vb6c3