#include "backend/webview2_client_abi.hpp"

#include <algorithm>
#include <cctype>
#include <cstring>

namespace vb6c3 {

namespace {

#include "backend/detail/util/webview2_client_abi.inc"

std::string normIid(const char* p) {
    std::string s;
    if (!p) return s;
    for (; *p; ++p) {
        const unsigned char c = static_cast<unsigned char>(*p);
        if (c == '{' || c == '}' || c == '-') continue;
        s.push_back(static_cast<char>(std::toupper(c)));
    }
    return s;
}

int findIfaceIndex(const std::string& iid) {
    const std::string want = normIid(iid.c_str());
    if (want.empty()) return -1;
    for (int i = 0; i < static_cast<int>(sizeof(kWebView2RawIfaces) / sizeof(kWebView2RawIfaces[0])); ++i) {
        if (normIid(kWebView2RawIfaces[i].iid) == want) return i;
    }
    return -1;
}

const WebView2RawMethod* findLocalMethod(const WebView2RawIface& iface, int32_t slot) {
    const int32_t start = 3 + iface.base_total;
    if (slot < start || slot >= start + static_cast<int32_t>(iface.nlocal)) return nullptr;
    return &iface.local[slot - start];
}

} // namespace

int webView2RawParamCount(const WebView2RawMethod* method) {
    return method ? static_cast<int>(method->nparams) : 0;
}

bool webView2RawIidKnown(const std::string& iid) {
    return findIfaceIndex(iid) >= 0;
}

const WebView2RawMethod* webView2RawMethodForIidSlot(const std::string& iid, int32_t slot) {
    int idx = findIfaceIndex(iid);
    while (idx >= 0) {
        const WebView2RawIface& iface = kWebView2RawIfaces[idx];
        if (slot >= 3 + iface.base_total) return findLocalMethod(iface, slot);
        idx = iface.base;
    }
    return nullptr;
}

} // namespace vb6c3