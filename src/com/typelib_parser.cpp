// VB6 TypeLib解析器实现 - P6.3 前期绑定支持
// 编译期使用Windows LoadTypeLib/ITypeInfo API

#include "com/typelib_parser.hpp"
#include "common/encoding.hpp"
#include <algorithm>
#include <cctype>
#include <cstdio>
#include <windows.h>
#include <oleauto.h>

namespace vb6c3 {

// --- typelib_parser.cpp: 加载入口（按路径 / CLSID / 名称 / ProgID 定位 TypeLib） ---

// P24-12: 扩展注册表路径中的环境变量 (如 %SystemRoot%)
static std::wstring expandEnvironmentStrings(const std::wstring& src) {
    DWORD len = ExpandEnvironmentStringsW(src.c_str(), nullptr, 0);
    if (len == 0) return src;
    std::wstring result(len - 1, L'\\0');
    ExpandEnvironmentStringsW(src.c_str(), &result[0], len);
    return result;
}

// 诊断消息走窄串 (stderr / c3-error.log 是 ACP 口径) => 宽串按 **CP_ACP** 窄串化。
// 不用 common/encoding.hpp 的 wideToUtf8: 那给 UTF-8, 非 ASCII 路径在 ACP 出口
// 会乱码 —— 比「打注册表原值」更糟 (那一份本来就是 ANSI)。
static std::string wideToAcpNarrow(const std::wstring& w) {
    if (w.empty()) return std::string();
    const int n = WideCharToMultiByte(CP_ACP, 0, w.c_str(), (int)w.size(),
                                      nullptr, 0, nullptr, nullptr);
    if (n <= 0) return std::string();
    std::string out(static_cast<size_t>(n), '\0');
    WideCharToMultiByte(CP_ACP, 0, w.c_str(), (int)w.size(), &out[0], n,
                        nullptr, nullptr);
    return out;
}

// ============================================================
// 构造/析构
// ============================================================

TypeLibParser::TypeLibParser(Diagnostics& diag)
    : diag_(diag) {}

TypeLibParser::~TypeLibParser() = default;

// ============================================================
// 公共接口
// ============================================================

std::unique_ptr<TypeLibResult> TypeLibParser::loadByProgId(const std::string& progId, bool silent) {
    // 1. 查找缓存
    ComCoClassInfo* cached = findCachedCoClass(progId);
    if (cached) {
        // 已缓存, 返回所在TypeLib的拷贝引用 (无需重新解析)
        // 返回nullptr表示已在缓存中, 调用方应使用findCachedCoClass
        return nullptr;
    }

    // 2. 从注册表查找TypeLib路径
    std::string tlbPath = findTypeLibPathForProgId(progId);
    if (tlbPath.empty()) {
        // silent模式: auto-load常用组件未安装是预期情况, 不报warning避免污染c3-error.log
        if (!silent) {
            diag_.warn(DiagnosticID::CodeGenUnsupportedFeature, SourceLocation{}, "TypeLib not found for ProgID: " + progId);
        }
        return nullptr;
    }

    // 3. 按路径加载
    return loadByPath(tlbPath);
}

std::unique_ptr<TypeLibResult> TypeLibParser::loadByPath(const std::string& tlbPath) {
    // P24-05: 规范化路径(短路径→长路径), 避免同DLL不同路径导致缓存未命中
    // 内部路径一律 UTF-8；直接按字节 widen 会把中文目录（如 …\TLB组件\）变成乱码，
    // LoadTypeLibEx 找不到文件 (hr=0x80029C4A)。
    std::wstring tlbPathW = utf8ToWide(tlbPath);
    tlbPathW = expandEnvironmentStrings(tlbPathW);  // P24-12: expand %SystemRoot% etc.
    wchar_t canonicalPath[MAX_PATH];
    DWORD len = GetLongPathNameW(tlbPathW.c_str(), canonicalPath, MAX_PATH);
    std::string canonPath;
    if (len > 0 && len < MAX_PATH) {
        // 统一转小写用于缓存比较 (Windows路径不区分大小写)
        canonPath = wideToUtf8(std::wstring(canonicalPath, canonicalPath + len));
        for (auto& c : canonPath) if (c < 0x80) c = static_cast<char>(std::tolower(static_cast<unsigned char>(c)));
    } else {
        canonPath = tlbPath;
        for (auto& c : canonPath) if (c < 0x80) c = static_cast<char>(std::tolower(static_cast<unsigned char>(c)));
    }

    // 检查缓存 (用规范化路径比较)
    for (auto& cached : cache_) {
        if (cached->canonPath == canonPath) {
            return nullptr;  // 已缓存
        }
    }

    // 加载TypeLib
    ITypeLib* pTypeLib = nullptr;
    HRESULT hr = LoadTypeLibEx(
        tlbPathW.c_str(),
        REGKIND_NONE,
        &pTypeLib
    );

    if (FAILED(hr) || !pTypeLib) {
        // 路径打**展开后**的那一份 (tlbPathW): 加载用的就是它, 消息若打注册表原值
        // (含 %CommonProgramFiles%) 会被读成「路径写错」—— 实际错因常是 32/64 位
        // 不匹配 (0x80029C4A = TYPE_E_CANTLOADLIBRARY: 32 位 DLL 在 64 位进程里必败)。
        // HRESULT 打 8 位十六进制: std::to_string 给的是十进制 (-2147312566),
        // 读不出这是个 HRESULT; 十六进制才是 HRESULT 的样子。
        char hrHex[16];
        snprintf(hrHex, sizeof(hrHex), "0x%08X", static_cast<unsigned int>(hr));
        diag_.warn(DiagnosticID::CodeGenUnsupportedFeature, SourceLocation{},
                   "Failed to load TypeLib: " + wideToAcpNarrow(tlbPathW) +
                   " (hr=" + hrHex + ")");
        return nullptr;
    }

    // 解析
    auto result = std::make_unique<TypeLibResult>();
    result->tlbPath = tlbPath;
    result->canonPath = canonPath;

    bool ok = parseTypeLib(pTypeLib, *result);
    pTypeLib->Release();

    if (!ok) {
        diag_.warn(DiagnosticID::CodeGenUnsupportedFeature, SourceLocation{},
                   "Failed to parse TypeLib: " + tlbPath);
        return nullptr;
    }

    // 链接coclass → default interface
    for (auto& cc : result->coclasses) {
        if (!cc->defaultIfaceName.empty()) {
            cc->defaultIface = result->findInterface(cc->defaultIfaceName);
        // P13.20: Link default source (event) interface
        if (!cc->defaultSourceIfaceName.empty()) {
            cc->defaultSourceIface = result->findInterface(cc->defaultSourceIfaceName);
        }
        }
    }

    // 缓存
    cache_.push_back(std::move(result));
    // 返回nullptr表示已缓存, 调用方应使用findCachedCoClass或cachedResults()
    return nullptr;
}

std::unique_ptr<TypeLibResult> TypeLibParser::loadByClsid(const std::string& clsidStr) {
    // P24-05: Object=行的GUID可能是TypeLib ID或CoClass CLSID
    // 先尝试按TypeLib ID直接查找 HKCR\TypeLib\{guid}, 失败再走CLSID反查

    // 免注册: 若该 GUID 等于某个已按路径/ProgID 载入并缓存的 TypeLib 的 LIBID, 直接命中,
    // 不走注册表也不报 VB4001。这样命令行 --typelib <file>（或 vbp Reference 携带有效路径）
    // 即可加载类型库, 无需事先 regsvr32 / 注册到 HKCR。runTypeLibImport 已保证路径先于 GUID 加载。
    {
        std::string want = clsidStr;
        for (auto& ch : want) ch = (char)std::toupper(static_cast<unsigned char>(ch));
        // 归一为大写带花括号 (iidToString 口径); 去空白
        std::string tmp;
        for (char ch : want) if (ch != ' ' && ch != '\t') tmp += ch;
        want = tmp;
        if (!want.empty() && want.front() != '{') want = "{" + want + "}";
        for (const auto& cached : cache_) {
            if (!cached->libidStr.empty() && cached->libidStr == want) {
                return nullptr;  // 已缓存 (由路径/ProgID 载入), 调用方用 cachedResults()
            }
        }
    }

    std::wstring guidW(clsidStr.begin(), clsidStr.end());

    // --- 尝试1: 直接按TypeLib ID查找 ---
    {
        std::wstring tlbidKey = L"TypeLib\\" + guidW;
        HKEY hTlbKey;
        if (RegOpenKeyExW(HKEY_CLASSES_ROOT, tlbidKey.c_str(), 0, KEY_READ, &hTlbKey) == ERROR_SUCCESS) {
            // TypeLib ID有效, 枚举版本找win32路径
            wchar_t version[32];
            DWORD verSz = sizeof(version);
            DWORD idx = 0;
            std::wstring latestPath;
            while (RegEnumKeyExW(hTlbKey, idx, version, &verSz, nullptr, nullptr, nullptr, nullptr) == ERROR_SUCCESS) {
                verSz = sizeof(version);
                std::wstring pathKey = tlbidKey + L"\\" + version + L"\\0\\win32";
                HKEY hPathKey;
                if (RegOpenKeyExW(HKEY_CLASSES_ROOT, pathKey.c_str(), 0, KEY_READ, &hPathKey) == ERROR_SUCCESS) {
                    wchar_t path[MAX_PATH];
                    DWORD pathSz = sizeof(path);
                    if (RegQueryValueExW(hPathKey, nullptr, nullptr, nullptr, (LPBYTE)path, &pathSz) == ERROR_SUCCESS) {
                        latestPath = path;
                    }
                    RegCloseKey(hPathKey);
                }
                idx++;
            }
            RegCloseKey(hTlbKey);
            if (!latestPath.empty()) {
                std::string pathStr(latestPath.begin(), latestPath.end());
                return loadByPath(pathStr);
            }
        }
    }

    // --- 尝试2: 按CoClass CLSID反查 TypeLib ---
    // 格式: HKCR\CLSID\{...}\TypeLib → {typelibid}
    CLSID clsid;
    HRESULT hr = CLSIDFromString(guidW.c_str(), &clsid);
    if (FAILED(hr)) return nullptr;

    // 查TypeLib子键
    std::wstring keyPath = L"CLSID\\" + guidW + L"\\TypeLib";
    HKEY hKey;
    if (RegOpenKeyExW(HKEY_CLASSES_ROOT, keyPath.c_str(), 0, KEY_READ, &hKey) != ERROR_SUCCESS) {
        // P24-04 续: GUID 既不在 HKCR\TypeLib (尝试1) 也不在 HKCR\CLSID (尝试2),
        // 说明该类型库未注册到本机. 此处原为静默返回, 会让早绑定 / GlobalNameSpace
        // 语法退化成"模块名.成员"并生成未定义符号 (实测 tests/test_vbman 的
        // VBMAN.Version → vb6_VBMAN_Version → LNK2019), 故给出明确诊断.
        diag_.warn(DiagnosticID::CodeGenUnsupportedFeature, SourceLocation{},
                   "TypeLib not registered for CLSID/LibID: " + clsidStr);
        return nullptr;
    }
    wchar_t tlbidStr[64];
    DWORD sz = sizeof(tlbidStr);
    if (RegQueryValueExW(hKey, nullptr, nullptr, nullptr, (LPBYTE)tlbidStr, &sz) != ERROR_SUCCESS) {
        RegCloseKey(hKey);
        return nullptr;
    }
    RegCloseKey(hKey);

    // TypeLib ID → 查TypeLib版本路径
    std::wstring tlbidKey2 = L"TypeLib\\" + std::wstring(tlbidStr);
    HKEY hTlbKey2;
    if (RegOpenKeyExW(HKEY_CLASSES_ROOT, tlbidKey2.c_str(), 0, KEY_READ, &hTlbKey2) != ERROR_SUCCESS) {
        return nullptr;
    }
    wchar_t version2[32];
    DWORD idx2 = 0;
    std::wstring latestPath2;
    while (RegEnumKeyExW(hTlbKey2, idx2, version2, &sz, nullptr, nullptr, nullptr, nullptr) == ERROR_SUCCESS) {
        sz = sizeof(version2);
        std::wstring pathKey = tlbidKey2 + L"\\" + version2 + L"\\0\\win32";
        HKEY hPathKey;
        if (RegOpenKeyExW(HKEY_CLASSES_ROOT, pathKey.c_str(), 0, KEY_READ, &hPathKey) == ERROR_SUCCESS) {
            wchar_t path[MAX_PATH];
            DWORD pathSz = sizeof(path);
            if (RegQueryValueExW(hPathKey, nullptr, nullptr, nullptr, (LPBYTE)path, &pathSz) == ERROR_SUCCESS) {
                latestPath2 = path;
            }
            RegCloseKey(hPathKey);
        }
        idx2++;
    }
    RegCloseKey(hTlbKey2);

    if (latestPath2.empty()) {
        // P24-04 续: 显式引用的 TypeLib GUID/LibID 未在注册表登记时此处静默返回,
        // 会让 GlobalNameSpace / 早绑定语法 (如 VBMAN.Version) 退化成"模块名.成员",
        // 生成未定义符号 vb6_VBMAN_Version, 直到链接期才以 LNK2019 暴露,
        // 把排查引向错误方向 (实测 tests/test_vbman). 这里给出明确诊断,
        // 指向"类型库未注册且未提供有效路径"这一实际原因.
        diag_.warn(DiagnosticID::CodeGenUnsupportedFeature, SourceLocation{},
                   "TypeLib not registered for CLSID/LibID: " + clsidStr);
        return nullptr;
    }

    std::string pathStr2(latestPath2.begin(), latestPath2.end());
    return loadByPath(pathStr2);
}

std::unique_ptr<TypeLibResult> TypeLibParser::loadByName(const std::string& name,
                                                          const std::string& version) {
    // 按TypeLib名称从注册表查找
    // 枚举 HKCR\TypeLib 下的子键, 匹配名称
    std::wstring nameW(name.begin(), name.end());
    std::wstring verW(version.begin(), version.end());

    HKEY hTlbRoot;
    if (RegOpenKeyExW(HKEY_CLASSES_ROOT, L"TypeLib", 0, KEY_READ, &hTlbRoot) != ERROR_SUCCESS) {
        return nullptr;
    }

    wchar_t tlbid[64];
    DWORD tlbidSz = sizeof(tlbid);
    DWORD idx = 0;
    while (RegEnumKeyExW(hTlbRoot, idx, tlbid, &tlbidSz, nullptr, nullptr, nullptr, nullptr) == ERROR_SUCCESS) {
        tlbidSz = sizeof(tlbid);
        // 检查此TLBID下是否有匹配版本
        std::wstring verKey = std::wstring(L"TypeLib\\") + tlbid + L"\\" + verW;
        HKEY hVer;
        if (RegOpenKeyExW(HKEY_CLASSES_ROOT, verKey.c_str(), 0, KEY_READ, &hVer) == ERROR_SUCCESS) {
            // 检查名称
            wchar_t tlbName[256];
            DWORD nameSz = sizeof(tlbName);
            if (RegQueryValueExW(hVer, nullptr, nullptr, nullptr, (LPBYTE)tlbName, &nameSz) == ERROR_SUCCESS) {
                if (_wcsicmp(tlbName, nameW.c_str()) == 0) {
                    RegCloseKey(hVer);
                    RegCloseKey(hTlbRoot);
                    // 找到! 加载win32路径
                    std::wstring pathKey = verKey + L"\\0\\win32";
                    HKEY hPath;
                    if (RegOpenKeyExW(HKEY_CLASSES_ROOT, pathKey.c_str(), 0, KEY_READ, &hPath) == ERROR_SUCCESS) {
                        wchar_t path[MAX_PATH];
                        DWORD pathSz = sizeof(path);
                        if (RegQueryValueExW(hPath, nullptr, nullptr, nullptr, (LPBYTE)path, &pathSz) == ERROR_SUCCESS) {
                            RegCloseKey(hPath);
                            // wchar_t → std::string (窄字符转换)
                            std::string pathStr;
                            DWORD charCount = pathSz / sizeof(wchar_t);
                            for (DWORD k = 0; k < charCount && path[k] != 0; k++) {
                                pathStr += (char)path[k];
                            }
                            return loadByPath(pathStr);
                        }
                        RegCloseKey(hPath);
                    }
                    return nullptr;
                }
            }
            RegCloseKey(hVer);
        }
        idx++;
    }
    RegCloseKey(hTlbRoot);
    return nullptr;
}

ComCoClassInfo* TypeLibParser::findCachedCoClass(const std::string& name) const {
    for (auto& tl : cache_) {
        ComCoClassInfo* cc = tl->findCoClass(name);
        if (cc) return cc;
    }
    return nullptr;
}

// ============================================================
// C30-11 第七刀: 内建 Scripting Runtime 类名兜底 (无 scrrun 类型库时)
// ============================================================
// 只登记**类名**: coclass + 空成员默认接口。不带成员签名是有意的 ——
// 内置 vb6com_fso.c / vb6com_dict.c 在运行期按名字 (GetIDsOfNames) 答，
// 编译期不需要 (也不应该) 再铺一份可能与实现走偏的签名表。
// C30-11 第十二刀: 上面那段理由已被新事实推翻 —— 表现在是**生成物**
// (src/com/builtin_scripting_sigs.inc，从本机 scrrun.dll 用 --dump-com-sigs 吐出来)，
// 且验收口径是「有库/无库两种编译发出的 C 必须逐字节相同」，不靠人盯，不会走偏。
// 于是成员签名一并登，没有 scrrun 的机器也能拿到与有库完全相同的编译期类型。
// clsidStr 留空: 免注册表那几条路都要求 clsidStr 非空。这里要说准确 —— 那几条路是
// C3 扩展 ComLib=（免注册 COM DLL）与 VB6 原生 Object= 行带来的 OCX 免注册激活，
// 两者都靠「真 CLSID」吃饭；内建表是「这台机器没有 scrrun」的兜底，恰恰不该进那几条路。
// 实例化走 comProgId (cgen_expr.cpp 的 New 分支)，不靠 clsidStr。
static std::string builtinLowerAscii(std::string s) {
    for (auto& ch : s) ch = static_cast<char>(std::tolower(static_cast<unsigned char>(ch)));
    return s;
}

// C30-11 第十二刀（自测开关专用）: 按 ProgID 前缀抠掉缓存里的 coclass。
// 为什么需要: `C3_TEST_NO_SCRRUN_TLB=1` 只拦 ProgID 预取，而 wshom.ocx (WScript.Shell)
// 的类型库会把 scrrun 的 coclass 一并 import 进来（实测 FileSystemObject 带真 CLSID
// {0D43FE01-...} 出现）；而且它们是**合并进 wshom 那份结果**的，按 tlbPath 扣不掉。
// 所以只能按 ProgID 前缀（"scripting."）扣类。
void TypeLibParser::dropCachedClassesByProgId(const std::string& progIdPrefix) {
    const std::string prefix = builtinLowerAscii(progIdPrefix);
    for (auto& tl : cache_) {
        if (!tl) continue;
        auto& ccs = tl->coclasses;
        ccs.erase(std::remove_if(ccs.begin(), ccs.end(), [&](const std::unique_ptr<ComCoClassInfo>& c) {
            return c && builtinLowerAscii(c->progId).compare(0, prefix.size(), prefix) == 0;
        }), ccs.end());
    }
}

void TypeLibParser::registerBuiltinScriptingTypelib() {
#include "builtin_scripting_sigs.inc"

    auto tl = std::unique_ptr<TypeLibResult>(new TypeLibResult());
    tl->name = "Microsoft Scripting Runtime";
    tl->version = "1.0";
    tl->tlbPath = "<builtin:scripting>";
    tl->canonPath = "<builtin:scripting>";
    tl->typeLibProjectName = "Scripting";

    for (const auto& r : kBuiltinClasses) {
        auto iface = std::unique_ptr<ComInterfaceInfo>(new ComInterfaceInfo());
        iface->name = r.iface;
        iface->iidStr = r.iid;
        iface->isDual = r.dual;          // 真库两样都是 true，照抄不自行简化
        iface->isDispatch = r.dispatch;  // comVtblBase = 7，不碰 vtable 直调
        iface->defaultMemberName = r.dfltName;        // P24-10: DISPID_VALUE=0 那枚
        iface->defaultMemberRealName = r.dfltReal;
        for (int i = 0; i < r.nmembers; i++) {
            const BuiltinMember& bm = r.members[i];
            ComMemberInfo m;
            m.realName = bm.real;
            m.name = builtinLowerAscii(bm.real);   // 与 parseInterface 一致: name 小写, realName 原样
            m.kind = bm.kind;
            m.returnType = bm.ret;
            m.memid = bm.memid;
            m.vtableIndex = bm.vtbl;
            for (int pi = 0; pi < bm.nparams; pi++) {
                ComParamInfo pa;
                pa.name = bm.params[pi].name;
                pa.type = bm.params[pi].type;
                pa.direction = bm.params[pi].dir;
                pa.isOptional = bm.params[pi].opt;
                m.params.push_back(std::move(pa));
            }
            iface->members.push_back(std::move(m));
        }
        const ComInterfaceInfo* ifacePtr = iface.get();
        tl->interfaces.push_back(std::move(iface));

        auto cc = std::unique_ptr<ComCoClassInfo>(new ComCoClassInfo());
        cc->name = r.cls;
        cc->progId = r.progId;
        cc->defaultIfaceName = r.iface;
        cc->defaultIface = ifacePtr;
        tl->coclasses.push_back(std::move(cc));
    }

    cache_.push_back(std::move(tl));
}

// P242: 自测开关 C3_TEST_NO_MSCOMCTL_TLB=1 用 —— 把已按注册表/路径/显式引用载入的
// MSCOMCTL.OCX 类型库整份从缓存剔掉 (不同于 Scripting 按 ProgID 扣类: 这里整库就是
// MSComctlLib, 名称/工程名/文件路径三选一命中即删; 注意别误删 MSCOMCTL2/MSCOMCT2)。
void TypeLibParser::dropCachedMscomctlTypelib() {
    cache_.erase(std::remove_if(cache_.begin(), cache_.end(),
        [](const std::unique_ptr<TypeLibResult>& tl) {
            if (!tl) return false;
            std::string nameLo = builtinLowerAscii(tl->name);
            std::string projLo = builtinLowerAscii(tl->typeLibProjectName);
            std::string pathLo = builtinLowerAscii(tl->tlbPath);
            if (nameLo == "mscomctllib" || projLo == "mscomctllib") return true;
            // mscomctl.ocx / mscomctl.ocx 前带路径均命中; mscomctl2.ocx 不在内
            return pathLo.find("mscomctl.ocx") != std::string::npos;
        }), cache_.end());
}

void TypeLibParser::registerBuiltinMscomctlTypelib() {
#include "builtin_mscomctl_sigs.inc"

    auto tl = std::unique_ptr<TypeLibResult>(new TypeLibResult());
    tl->name = "MSComctlLib";
    tl->version = "2.2";
    tl->tlbPath = "<builtin:mscomctl>";
    tl->canonPath = "<builtin:mscomctl>";
    tl->typeLibProjectName = "MSComctlLib";

    std::vector<const ComInterfaceInfo*> ifacePtrs;
    const size_t ifaceCount = sizeof(kMscomctlIfaces) / sizeof(kMscomctlIfaces[0]);
    ifacePtrs.reserve(ifaceCount);
    for (size_t ii = 0; ii < ifaceCount; ++ii) {
        const BuiltinIface& r = kMscomctlIfaces[ii];
        auto iface = std::unique_ptr<ComInterfaceInfo>(new ComInterfaceInfo());
        iface->name = r.name;
        iface->iidStr = r.iid;
        iface->isDual = r.dual;
        iface->isDispatch = r.dispatch;
        iface->defaultMemberName = r.dfltName;
        iface->defaultMemberRealName = r.dfltReal;
        for (int i = 0; i < r.nmembers; i++) {
            const BuiltinMember& bm = r.members[i];
            ComMemberInfo m;
            m.realName = bm.real;
            m.name = builtinLowerAscii(bm.real);
            m.kind = bm.kind;
            m.returnType = bm.ret;
            if (bm.retName && bm.retName[0]) m.returnTypeName = bm.retName;
            m.memid = bm.memid;
            m.vtableIndex = bm.vtbl;
            for (int pi = 0; pi < bm.nparams; pi++) {
                ComParamInfo pa;
                pa.name = bm.params[pi].name;
                pa.type = bm.params[pi].type;
                pa.direction = bm.params[pi].dir;
                pa.isOptional = bm.params[pi].opt;
                if (bm.params[pi].typeName && bm.params[pi].typeName[0])
                    pa.typeName = bm.params[pi].typeName;
                m.params.push_back(std::move(pa));
            }
            iface->members.push_back(std::move(m));
        }
        const ComInterfaceInfo* ifacePtr = iface.get();
        ifacePtrs.push_back(ifacePtr);
        tl->interfaces.push_back(std::move(iface));
    }

    const size_t classCount = sizeof(kMscomctlClasses) / sizeof(kMscomctlClasses[0]);
    for (size_t ci = 0; ci < classCount; ++ci) {
        const BuiltinClass& r = kMscomctlClasses[ci];
        auto cc = std::unique_ptr<ComCoClassInfo>(new ComCoClassInfo());
        cc->name = r.cls;
        cc->progId = r.progId;
        if (r.clsid && r.clsid[0]) cc->clsidStr = r.clsid;
        cc->defaultIfaceName = r.ifaceIdx >= 0 ? ifacePtrs[r.ifaceIdx]->name : "";
        cc->defaultIface = r.ifaceIdx >= 0 ? ifacePtrs[r.ifaceIdx] : nullptr;
        if (r.sourceIdx >= 0 && r.sourceIdx < (int)ifacePtrs.size()) {
            const ComInterfaceInfo* src = ifacePtrs[r.sourceIdx];
            cc->defaultSourceIfaceName = src->name;
            cc->defaultSourceIface = src;
            cc->sourceIfaceNames.push_back(src->name);
        }
        tl->coclasses.push_back(std::move(cc));
    }

    const size_t enumCount = sizeof(kMscomctlEnums) / sizeof(kMscomctlEnums[0]);
    for (size_t ei = 0; ei < enumCount; ++ei) {
        const BuiltinEnum& r = kMscomctlEnums[ei];
        auto en = std::unique_ptr<ComEnumInfo>(new ComEnumInfo());
        en->name = r.name;
        en->lowerName = builtinLowerAscii(r.name);
        for (int mi = 0; mi < r.nmembers; ++mi) {
            ComEnumMemberInfo em;
            em.name = r.members[mi].name;
            em.lowerName = builtinLowerAscii(em.name);
            em.value = r.members[mi].value;
            en->members.push_back(std::move(em));
        }
        tl->enums.push_back(std::move(en));
    }

    cache_.push_back(std::move(tl));
}

// b1001: 自测开关 C3_TEST_NO_COMDLG_TLB=1 用 —— 把已按注册表/路径/显式引用载入的
// COMDLG32.OCX 类型库整份从缓存剔掉。按库名/工程名/文件路径三选一命中即删;
// 注意只认 "comdlg32.ocx", 不误删系统 comdlg32.dll 或其他带 comdlg 字样的库。
void TypeLibParser::dropCachedMsdglTypelib() {
    cache_.erase(std::remove_if(cache_.begin(), cache_.end(),
        [](const std::unique_ptr<TypeLibResult>& tl) {
            if (!tl) return false;
            std::string nameLo = builtinLowerAscii(tl->name);
            std::string projLo = builtinLowerAscii(tl->typeLibProjectName);
            std::string pathLo = builtinLowerAscii(tl->tlbPath);
            if (nameLo == "mscomdlg" || projLo == "mscomdlg") return true;
            return pathLo.find("comdlg32.ocx") != std::string::npos;
        }), cache_.end());
}

void TypeLibParser::registerBuiltinMsdglTypelib() {
#include "builtin_msdgl_sigs.inc"

    auto tl = std::unique_ptr<TypeLibResult>(new TypeLibResult());
    tl->name = "MSComDlg";
    tl->version = "1.2";
    tl->tlbPath = "<builtin:mscomdlg>";
    tl->canonPath = "<builtin:mscomdlg>";
    tl->typeLibProjectName = "MSComDlg";

    std::vector<const ComInterfaceInfo*> ifacePtrs;
    const size_t ifaceCount = sizeof(kMsdglIfaces) / sizeof(kMsdglIfaces[0]);
    ifacePtrs.reserve(ifaceCount);
    for (size_t ii = 0; ii < ifaceCount; ++ii) {
        const BuiltinIface& r = kMsdglIfaces[ii];
        auto iface = std::unique_ptr<ComInterfaceInfo>(new ComInterfaceInfo());
        iface->name = r.name;
        iface->iidStr = r.iid;
        iface->isDual = r.dual;
        iface->isDispatch = r.dispatch;
        iface->defaultMemberName = r.dfltName;
        iface->defaultMemberRealName = r.dfltReal;
        for (int i = 0; i < r.nmembers; i++) {
            const BuiltinMember& bm = r.members[i];
            ComMemberInfo m;
            m.realName = bm.real;
            m.name = builtinLowerAscii(bm.real);
            m.kind = bm.kind;
            m.returnType = bm.ret;
            if (bm.retName && bm.retName[0]) m.returnTypeName = bm.retName;
            m.memid = bm.memid;
            m.vtableIndex = bm.vtbl;
            for (int pi = 0; pi < bm.nparams; pi++) {
                ComParamInfo pa;
                pa.name = bm.params[pi].name;
                pa.type = bm.params[pi].type;
                pa.direction = bm.params[pi].dir;
                pa.isOptional = bm.params[pi].opt;
                if (bm.params[pi].typeName && bm.params[pi].typeName[0])
                    pa.typeName = bm.params[pi].typeName;
                m.params.push_back(std::move(pa));
            }
            iface->members.push_back(std::move(m));
        }
        const ComInterfaceInfo* ifacePtr = iface.get();
        ifacePtrs.push_back(ifacePtr);
        tl->interfaces.push_back(std::move(iface));
    }

    const size_t classCount = sizeof(kMsdglClasses) / sizeof(kMsdglClasses[0]);
    for (size_t ci = 0; ci < classCount; ++ci) {
        const BuiltinClass& r = kMsdglClasses[ci];
        auto cc = std::unique_ptr<ComCoClassInfo>(new ComCoClassInfo());
        cc->name = r.cls;
        cc->progId = r.progId;
        if (r.clsid && r.clsid[0]) cc->clsidStr = r.clsid;
        cc->defaultIfaceName = r.ifaceIdx >= 0 ? ifacePtrs[r.ifaceIdx]->name : "";
        cc->defaultIface = r.ifaceIdx >= 0 ? ifacePtrs[r.ifaceIdx] : nullptr;
        if (r.sourceIdx >= 0 && r.sourceIdx < (int)ifacePtrs.size()) {
            const ComInterfaceInfo* src = ifacePtrs[r.sourceIdx];
            cc->defaultSourceIfaceName = src->name;
            cc->defaultSourceIface = src;
            cc->sourceIfaceNames.push_back(src->name);
        }
        tl->coclasses.push_back(std::move(cc));
    }

    const size_t enumCount = sizeof(kMsdglEnums) / sizeof(kMsdglEnums[0]);
    for (size_t ei = 0; ei < enumCount; ++ei) {
        const BuiltinEnum& r = kMsdglEnums[ei];
        auto en = std::unique_ptr<ComEnumInfo>(new ComEnumInfo());
        en->name = r.name;
        en->lowerName = builtinLowerAscii(r.name);
        for (int mi = 0; mi < r.nmembers; ++mi) {
            ComEnumMemberInfo em;
            em.name = r.members[mi].name;
            em.lowerName = builtinLowerAscii(em.name);
            em.value = r.members[mi].value;
            en->members.push_back(std::move(em));
        }
        tl->enums.push_back(std::move(en));
    }

    cache_.push_back(std::move(tl));
}

// b1002: 自测开关 C3_TEST_NO_TABCTL_TLB=1 用 —— 把已载入的 TABCTL32.OCX
// 类型库整份从缓存剔掉。按库名/工程名/路径三选一命中即删; 只认 "tabctl32.ocx",
// 不误删同名的其他 tab 控件/系统 DLL。
void TypeLibParser::dropCachedTabdlgTypelib() {
    cache_.erase(std::remove_if(cache_.begin(), cache_.end(),
        [](const std::unique_ptr<TypeLibResult>& tl) {
            if (!tl) return false;
            std::string nameLo = builtinLowerAscii(tl->name);
            std::string projLo = builtinLowerAscii(tl->typeLibProjectName);
            std::string pathLo = builtinLowerAscii(tl->tlbPath);
            if (nameLo == "tabdlg" || projLo == "tabdlg") return true;
            return pathLo.find("tabctl32.ocx") != std::string::npos;
        }), cache_.end());
}

void TypeLibParser::registerBuiltinTabdlgTypelib() {
#include "builtin_tabdlg_sigs.inc"

    auto tl = std::unique_ptr<TypeLibResult>(new TypeLibResult());
    tl->name = "TabDlg";
    tl->version = "1.1";
    tl->tlbPath = "<builtin:tabdlg>";
    tl->canonPath = "<builtin:tabdlg>";
    tl->typeLibProjectName = "TabDlg";

    std::vector<const ComInterfaceInfo*> ifacePtrs;
    const size_t ifaceCount = sizeof(kTabdlgIfaces) / sizeof(kTabdlgIfaces[0]);
    ifacePtrs.reserve(ifaceCount);
    for (size_t ii = 0; ii < ifaceCount; ++ii) {
        const BuiltinIface& r = kTabdlgIfaces[ii];
        auto iface = std::unique_ptr<ComInterfaceInfo>(new ComInterfaceInfo());
        iface->name = r.name;
        iface->iidStr = r.iid;
        iface->isDual = r.dual;
        iface->isDispatch = r.dispatch;
        iface->defaultMemberName = r.dfltName;
        iface->defaultMemberRealName = r.dfltReal;
        for (int i = 0; i < r.nmembers; i++) {
            const BuiltinMember& bm = r.members[i];
            ComMemberInfo m;
            m.realName = bm.real;
            m.name = builtinLowerAscii(bm.real);
            m.kind = bm.kind;
            m.returnType = bm.ret;
            if (bm.retName && bm.retName[0]) m.returnTypeName = bm.retName;
            m.memid = bm.memid;
            m.vtableIndex = bm.vtbl;
            for (int pi = 0; pi < bm.nparams; pi++) {
                ComParamInfo pa;
                pa.name = bm.params[pi].name;
                pa.type = bm.params[pi].type;
                pa.direction = bm.params[pi].dir;
                pa.isOptional = bm.params[pi].opt;
                if (bm.params[pi].typeName && bm.params[pi].typeName[0])
                    pa.typeName = bm.params[pi].typeName;
                m.params.push_back(std::move(pa));
            }
            iface->members.push_back(std::move(m));
        }
        const ComInterfaceInfo* ifacePtr = iface.get();
        ifacePtrs.push_back(ifacePtr);
        tl->interfaces.push_back(std::move(iface));
    }

    const size_t classCount = sizeof(kTabdlgClasses) / sizeof(kTabdlgClasses[0]);
    for (size_t ci = 0; ci < classCount; ++ci) {
        const BuiltinClass& r = kTabdlgClasses[ci];
        auto cc = std::unique_ptr<ComCoClassInfo>(new ComCoClassInfo());
        cc->name = r.cls;
        cc->progId = r.progId;
        if (r.clsid && r.clsid[0]) cc->clsidStr = r.clsid;
        cc->defaultIfaceName = r.ifaceIdx >= 0 ? ifacePtrs[r.ifaceIdx]->name : "";
        cc->defaultIface = r.ifaceIdx >= 0 ? ifacePtrs[r.ifaceIdx] : nullptr;
        if (r.sourceIdx >= 0 && r.sourceIdx < (int)ifacePtrs.size()) {
            const ComInterfaceInfo* src = ifacePtrs[r.sourceIdx];
            cc->defaultSourceIfaceName = src->name;
            cc->defaultSourceIface = src;
            cc->sourceIfaceNames.push_back(src->name);
        }
        tl->coclasses.push_back(std::move(cc));
    }

    const size_t enumCount = sizeof(kTabdlgEnums) / sizeof(kTabdlgEnums[0]);
    for (size_t ei = 0; ei < enumCount; ++ei) {
        const BuiltinEnum& r = kTabdlgEnums[ei];
        auto en = std::unique_ptr<ComEnumInfo>(new ComEnumInfo());
        en->name = r.name;
        en->lowerName = builtinLowerAscii(r.name);
        for (int mi = 0; mi < r.nmembers; ++mi) {
            ComEnumMemberInfo em;
            em.name = r.members[mi].name;
            em.lowerName = builtinLowerAscii(em.name);
            em.value = r.members[mi].value;
            en->members.push_back(std::move(em));
        }
        tl->enums.push_back(std::move(en));
    }

    cache_.push_back(std::move(tl));
}

// b1003: 自测开关 C3_TEST_NO_MSCOMCT2_TLB=1 用 —— 把已载入的 MSCOMCT2.OCX
// 类型库整份从缓存剔掉。按库名/工程名/路径三选一命中即删; 只认 "mscomct2.ocx",
// 不碰 MSCOMCTL.OCX (mscomctl.ocx) 或其他库。
void TypeLibParser::dropCachedMscomct2Typelib() {
    cache_.erase(std::remove_if(cache_.begin(), cache_.end(),
        [](const std::unique_ptr<TypeLibResult>& tl) {
            if (!tl) return false;
            std::string nameLo = builtinLowerAscii(tl->name);
            std::string projLo = builtinLowerAscii(tl->typeLibProjectName);
            std::string pathLo = builtinLowerAscii(tl->tlbPath);
            if (nameLo == "mscomctl2" || projLo == "mscomctl2") return true;
            return pathLo.find("mscomct2.ocx") != std::string::npos;
        }), cache_.end());
}

void TypeLibParser::registerBuiltinMscomct2Typelib() {
#include "builtin_mscomct2_sigs.inc"

    auto tl = std::unique_ptr<TypeLibResult>(new TypeLibResult());
    tl->name = "MSComCtl2";
    tl->version = "2.0";
    tl->tlbPath = "<builtin:mscomct2>";
    tl->canonPath = "<builtin:mscomct2>";
    tl->typeLibProjectName = "MSComCtl2";

    std::vector<const ComInterfaceInfo*> ifacePtrs;
    const size_t ifaceCount = sizeof(kMscomct2Ifaces) / sizeof(kMscomct2Ifaces[0]);
    ifacePtrs.reserve(ifaceCount);
    for (size_t ii = 0; ii < ifaceCount; ++ii) {
        const BuiltinIface& r = kMscomct2Ifaces[ii];
        auto iface = std::unique_ptr<ComInterfaceInfo>(new ComInterfaceInfo());
        iface->name = r.name;
        iface->iidStr = r.iid;
        iface->isDual = r.dual;
        iface->isDispatch = r.dispatch;
        iface->defaultMemberName = r.dfltName;
        iface->defaultMemberRealName = r.dfltReal;
        for (int i = 0; i < r.nmembers; i++) {
            const BuiltinMember& bm = r.members[i];
            ComMemberInfo m;
            m.realName = bm.real;
            m.name = builtinLowerAscii(bm.real);
            m.kind = bm.kind;
            m.returnType = bm.ret;
            if (bm.retName && bm.retName[0]) m.returnTypeName = bm.retName;
            m.memid = bm.memid;
            m.vtableIndex = bm.vtbl;
            for (int pi = 0; pi < bm.nparams; pi++) {
                ComParamInfo pa;
                pa.name = bm.params[pi].name;
                pa.type = bm.params[pi].type;
                pa.direction = bm.params[pi].dir;
                pa.isOptional = bm.params[pi].opt;
                if (bm.params[pi].typeName && bm.params[pi].typeName[0])
                    pa.typeName = bm.params[pi].typeName;
                m.params.push_back(std::move(pa));
            }
            iface->members.push_back(std::move(m));
        }
        const ComInterfaceInfo* ifacePtr = iface.get();
        ifacePtrs.push_back(ifacePtr);
        tl->interfaces.push_back(std::move(iface));
    }

    const size_t classCount = sizeof(kMscomct2Classes) / sizeof(kMscomct2Classes[0]);
    for (size_t ci = 0; ci < classCount; ++ci) {
        const BuiltinClass& r = kMscomct2Classes[ci];
        auto cc = std::unique_ptr<ComCoClassInfo>(new ComCoClassInfo());
        cc->name = r.cls;
        cc->progId = r.progId;
        if (r.clsid && r.clsid[0]) cc->clsidStr = r.clsid;
        cc->defaultIfaceName = r.ifaceIdx >= 0 ? ifacePtrs[r.ifaceIdx]->name : "";
        cc->defaultIface = r.ifaceIdx >= 0 ? ifacePtrs[r.ifaceIdx] : nullptr;
        if (r.sourceIdx >= 0 && r.sourceIdx < (int)ifacePtrs.size()) {
            const ComInterfaceInfo* src = ifacePtrs[r.sourceIdx];
            cc->defaultSourceIfaceName = src->name;
            cc->defaultSourceIface = src;
            cc->sourceIfaceNames.push_back(src->name);
        }
        tl->coclasses.push_back(std::move(cc));
    }

    const size_t enumCount = sizeof(kMscomct2Enums) / sizeof(kMscomct2Enums[0]);
    for (size_t ei = 0; ei < enumCount; ++ei) {
        const BuiltinEnum& r = kMscomct2Enums[ei];
        auto en = std::unique_ptr<ComEnumInfo>(new ComEnumInfo());
        en->name = r.name;
        en->lowerName = builtinLowerAscii(r.name);
        for (int mi = 0; mi < r.nmembers; ++mi) {
            ComEnumMemberInfo em;
            em.name = r.members[mi].name;
            em.lowerName = builtinLowerAscii(em.name);
            em.value = r.members[mi].value;
            en->members.push_back(std::move(em));
        }
        tl->enums.push_back(std::move(en));
    }

    cache_.push_back(std::move(tl));
}


std::string TypeLibParser::findTypeLibPathForProgId(const std::string& progId) {
    // HKCR\ProgID\CLSID → CLSID值
    // HKCR\CLSID\{clsid}\TypeLib → TypeLib ID
    // HKCR\TypeLib\{tlbid}\{version}\0\win32 → 路径

    std::wstring progIdW(progId.begin(), progId.end());

    // 1. ProgID → CLSID
    CLSID clsid;
    HRESULT hr = CLSIDFromProgID(progIdW.c_str(), &clsid);
    if (FAILED(hr)) return {};

    // 2. CLSID → TypeLib ID
    OLECHAR clsidStr[64];
    StringFromGUID2(clsid, clsidStr, 64);
    std::wstring clsidKey = L"CLSID\\" + std::wstring(clsidStr) + L"\\TypeLib";

    HKEY hKey;
    if (RegOpenKeyExW(HKEY_CLASSES_ROOT, clsidKey.c_str(), 0, KEY_READ, &hKey) != ERROR_SUCCESS) {
        return {};
    }

    wchar_t tlbidStr[64];
    DWORD sz = sizeof(tlbidStr);
    if (RegQueryValueExW(hKey, nullptr, nullptr, nullptr, (LPBYTE)tlbidStr, &sz) != ERROR_SUCCESS) {
        RegCloseKey(hKey);
        return {};
    }
    RegCloseKey(hKey);

    // 3. TypeLib ID → 找最新版本 → win32路径
    std::wstring tlbKey = L"TypeLib\\" + std::wstring(tlbidStr);
    HKEY hTlbKey;
    if (RegOpenKeyExW(HKEY_CLASSES_ROOT, tlbKey.c_str(), 0, KEY_READ, &hTlbKey) != ERROR_SUCCESS) {
        return {};
    }

    // 枚举版本子键, 选最大的
    wchar_t bestVer[32] = {};
    DWORD idx = 0;
    wchar_t verBuf[32];
    DWORD verSz = sizeof(verBuf);
    while (RegEnumKeyExW(hTlbKey, idx, verBuf, &verSz, nullptr, nullptr, nullptr, nullptr) == ERROR_SUCCESS) {
        if (wcscmp(verBuf, bestVer) > 0) {
            wcscpy_s(bestVer, verBuf);
        }
        verSz = sizeof(verBuf);
        idx++;
    }
    RegCloseKey(hTlbKey);

    if (bestVer[0] == 0) return {};

    // 4. win32路径
    std::wstring pathKey = tlbKey + L"\\" + bestVer + L"\\0\\win32";
    HKEY hPathKey;
    if (RegOpenKeyExW(HKEY_CLASSES_ROOT, pathKey.c_str(), 0, KEY_READ, &hPathKey) != ERROR_SUCCESS) {
        return {};
    }

    wchar_t path[MAX_PATH];
    DWORD pathSz = sizeof(path);
    if (RegQueryValueExW(hPathKey, nullptr, nullptr, nullptr, (LPBYTE)path, &pathSz) != ERROR_SUCCESS) {
        RegCloseKey(hPathKey);
        return {};
    }
    RegCloseKey(hPathKey);

    // 转换为窄字符串
    std::string result;
    for (DWORD i = 0; i < pathSz / sizeof(wchar_t); i++) {
        if (path[i] == 0) break;
        result += (char)path[i];
    }
    return result;
}

} // namespace vb6c3
