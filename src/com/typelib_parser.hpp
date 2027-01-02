#pragma once
// VB6 TypeLib解析器 - P6.3 前期绑定支持
// 编译期使用Windows LoadTypeLib/ITypeInfo API提取类型库信息
// 注册COM coclass/接口/方法签名到符号表

#include "common/types.hpp"
#include "common/diagnostics.hpp"
#include <algorithm>
#include <string>
#include <vector>
#include <unordered_map>
#include <memory>

// Windows COM类型前置声明 (编译期仅Windows可用)
typedef struct tagTYPEATTR TYPEATTR;
typedef struct tagFUNCDESC FUNCDESC;
typedef struct tagVARDESC VARDESC;
typedef struct tagELEMDESC ELEMDESC;
typedef struct tagTYPEDESC TYPEDESC;
typedef struct tagPARAMDESC PARAMDESC;

namespace vb6c3 {

// ============================================================
// COM方法/属性描述 (从ITypeInfo提取)
// ============================================================

enum class ComMemberKind : uint8_t {
    Method,         // 普通方法 (INVOKE_FUNC)
    PropertyGet,    // 属性读取 (INVOKE_PROPERTYGET)
    PropertyPut,    // 属性赋值 (INVOKE_PROPERTYPUT)
    PropertyPutRef, // 属性引用赋值 (INVOKE_PROPERTYPUTREF)
};

enum class ComParamDir : uint8_t {
    In,     // [in] 参数
    Out,    // [out] 参数
    InOut,  // [in,out] 参数
    RetVal, // [out, retval] 返回值参数
};

struct ComParamInfo {
    std::string name;           // 参数名
    Vb6Type type = Vb6Type::Variant;    // VB6类型 (带初值: 这枚字段会被发码期当"这成员是什么型"的答案读)
    ComParamDir direction = ComParamDir::In;  // 参数方向
    bool isOptional = false;   // Optional参数
    bool hasDefault = false;   // 有默认值
    // 账 #305 第62刀 (blade-462): TYPEDESC = VT_PTR → (VT_SAFEARRAY | VT_ARRAY 元素)。
    // VB6 ParamArray 的 wire 是 &psa (LPSAFEARRAY*), MIDL 对 SAFEARRAY(VARIANT)* 的 C 绑定同为
    // SAFEARRAY** —— 此标志让 sink 桩/客户端按双指针摆槽, 进体解层交 SAFEARRAY* (vb6_PA_* 主人)。
    bool isParamArray = false;
    // 账 #305 第62刀 (blade-462): VT_PTR→VT_VARIANT 精确链 ([in,out] VARIANT* / [retval] VARIANT*)——
    //   wire=指针; 与裸 VT_VARIANT (MIDL struct 按值) 分档, 不得互串 (wqweto 型 tlb 全是指针链)。
    bool isVariantRef = false;
    // 账 #305 第446刀 (具名类型地基): 具名用户类型原名 (接口/UDT/enum 的 TKIND 名), 内置=空。
    std::string typeName;
    // 通用纯 vtable 客户端调用：TypeLib TYPEDESC 还原出的真实 C ABI 类型
    // (如 int32_t*、ICoreWebView2Settings**、wchar_t*、CURRENCY*、tagRECT)。
    std::string abiType;
};

struct ComRecordFieldInfo {
    std::string name;
    // 数组字段 (VT_CARRAY) 存**元素类型**，维度另存 arrayDims；非数组字段即字段本身类型。
    std::string abiType;
    uint32_t offset = 0;
    uint32_t size = 0;
    // 定长数组各维元素数 (VB 顺序, 外→内)；非数组为空。
    std::vector<uint32_t> arrayDims;
};

struct ComRecordInfo {
    std::string name;
    std::vector<ComRecordFieldInfo> fields;
    uint32_t size = 0;
};

struct ComMemberInfo {
    std::string name;           // 方法/属性名 (小写, 用于查找)
    std::string realName;       // 原始名称 (保留大小写)
    ComMemberKind kind = ComMemberKind::Method;      // 成员类别
    // 账 #245: returnType 会被 driver_semantics 复制进 Symbol::ComMethodSig, 再被发码期
    // 当「这枚 COM 属性是什么型」的唯一答案读。曾经它没有初值, 而 parseVarDesc 只在
    // VAR_PERINSTANCE 那支赋值 ⇒ VAR_PROPERTY (dual 接口的属性 VARDESC, 如 stdole 的
    // StdFont.Name) 交出去的是没赋过值的 16 位字段: 同一枚二进制连跑三次读到
    // 29620/6971/50156, 换台工具链编出的二进制就落进另一个档 ⇒ 同一笔提交的发码分家
    // (泛型 ComGetProp ⇄ vb6_ComGetIntProp, 而 Name 是 BSTR)。初值 = Variant = "不知道"。
    Vb6Type returnType = Vb6Type::Variant;  // 返回类型 (Method/PropertyGet)
    std::string returnTypeName;  // 账 #305 第446刀 (具名类型地基): 返回具名用户类型原名, 内置=空
    // 通用纯 vtable 客户端调用：FUNCDESC.elemdescFunc 的真实 C ABI 返回类型，
    // 以及它是否 HRESULT（COM 标准返回槽，需要检查 HRESULT 并在失败时抛错）。
    std::string returnAbiType;
    bool returnsHresult = false;
    std::vector<ComParamInfo> params;  // 参数列表
    int32_t memid = 0;          // DISPID (成员ID)
    int32_t vtableIndex = -1;   // vtable偏移 (前期绑定用)
    CallConv callConv = CallConv::StdCall;  // 调用约定
    // 账 #b847 (KafraDesk 簇 B): 模块级 VAR_CONST 常量值。此前 parseVarDesc 只抽名字/类型,
    //   没带值 → driver_semantics 即便登记 mod->constants 也无值可用 (COL_SYS_MASK 等裸用 C2065)。
    bool hasConstValue = false;
    int64_t constIntValue = 0;
    // 账 #b851 (KafraDesk 簇 D/A3): TKIND_MODULE 函数的 [dllimport] 入口元数据
    //   (ITypeInfo::GetDllEntry)。WinSubHook.tlb 的 Gdi32/Kernel32/User32 模块用它声明
    //   全局可调用的 Win32 API (CopyMemory→kernel32.dll:RtlMoveMemory、
    //   GetVersionEx→GetVersionExA、RegisterClassEx→RegisterClassExA …)。
    //   空 = 非 dllimport 函数 (普通 ActiveX DLL 模块函数)。
    bool hasDllEntry = false;
    std::string dllName;
    std::string dllEntry;       // 真实导出名 (Alias 之后, 大小写敏感)
};

// ============================================================
// COM接口描述
// ============================================================

struct ComInterfaceInfo {
    std::string name;           // 接口名 (如 "IFileSystem3")
    std::string iidStr;         // IID字符串 (如 "{2A0A3E20-...}")
    std::string baseIidStr;     // 基接口 IID (纯 vtable 继承链用)
    bool isDual = false;        // 双重接口 (dispinterface + vtable)
    bool isDispatch = false;    // 纯IDispatch接口
    std::vector<ComMemberInfo> members;  // 方法/属性列表

    // P24-10: 默认成员 (DISPID_VALUE=0), 如 Collection.Item / Dictionary.Item
    // VB6语义: obj(args) 等价于 obj.DefaultMember(args)
    std::string defaultMemberName;       // 小写, 用于查找
    std::string defaultMemberRealName;   // 原始大小写, 用于代码生成

    // 按名称查找成员 (小写)
    const ComMemberInfo* findMember(const std::string& lowerName) const {
        for (auto& m : members) {
            if (m.name == lowerName) return &m;
        }
        return nullptr;
    }

};

// ============================================================
// COM coclass描述
// ============================================================

struct ComCoClassInfo {
    std::string name;           // coclass名 (如 "FileSystemObject")
    std::string progId;         // ProgID (如 "Scripting.FileSystemObject")
    std::string clsidStr;       // CLSID字符串
    std::string defaultIfaceName;  // 默认接口名
    const ComInterfaceInfo* defaultIface = nullptr;  // 默认接口指针 (解析后填充)
    // P13.20: Event source interface (IMPLTYPEFLAG_FSOURCE)
    std::string defaultSourceIfaceName;   // 默认事件源接口名
    const ComInterfaceInfo* defaultSourceIface = nullptr;  // 默认事件源接口指针
    std::vector<std::string> sourceIfaceNames;  // 所有事件源接口名列表
    // P24-04: VB_GlobalNameSpace = True 的coclass, 其默认接口的Public方法提升为全局符号
    // 检测启发式: TYPEFLAG_FPREDECLID + 默认接口有与TypeLib项目名同名的方法, 或名字含"Global"
    bool isGlobalNamespace = false;
    // VB6 全局对象 (appobject): coclass TYPEATTR 带 TYPEFLAG_FAPPOBJECT —— 裸类名
    // 即该 coclass 的进程级单例, 成员直接挂其上, 无需 CreateObject。Codejock 各
    // 套件的 *GlobalSettings 与 VB6 GlobalMultiUse 类都打这枚旗标; 普通控件
    // coclass 不带 (实测 CommandBars=0x26, CommandBarsGlobalSettings=0xB)。
    bool isAppObject = false;
};

// ============================================================
// COM模块描述 (P24-04: TKIND_MODULE → ActiveX DLL全局函数)
// VB6 ActiveX DLL中的标准模块(.bas) Public函数在TypeLib中记录为TKIND_MODULE
// 调用方式: VBMAN.Version() — 工程名为命名空间, 非COM对象创建
// ============================================================

struct ComModuleInfo {
    std::string name;           // 模块名 (= VB6工程名, 如 "VBMAN")
    std::string dllPath;        // 源DLL路径 (从TypeLib文件路径推断)
    std::vector<ComMemberInfo> functions;  // 模块级全局函数
    std::vector<ComMemberInfo> constants;  // 模块级常量

    // 按名称查找函数 (小写)
    const ComMemberInfo* findFunction(const std::string& lowerName) const {
        for (auto& f : functions) {
            if (f.name == lowerName) return &f;
        }
        return nullptr;
    }
};

// ============================================================
// Fix 018: COM枚举类型描述 (TKIND_ENUM → 枚举成员)
// VB6 引用 COM 类型库后, 枚举成员作为全局可见的命名常量
// (如 Scripting.Runtime 的 TextCompare, ADO 的 adStateClosed)
// ============================================================

struct ComEnumMemberInfo {
    std::string name;           // 成员名 (原始大小写, 如 "TextCompare")
    std::string lowerName;      // 小写 (查找用)
    int64_t value = 0;          // 枚举值 (来自 VARDESC.lpvarValue)
};

struct ComEnumInfo {
    std::string name;           // 枚举类型名 (如 "CompareMethod")
    std::string lowerName;      // 小写
    std::vector<ComEnumMemberInfo> members;
};

// ============================================================
// TypeLib解析结果
// ============================================================

struct TypeLibResult {
    std::string name;           // 类型库名 (如 "Microsoft Scripting Runtime")
    std::string version;        // 版本 (如 "1.0")
    std::string libidStr;       // TypeLib LIBID (大写带花括号, iidToString 口径), 供 loadByClsid 免注册缓存命中
    std::string tlbPath;        // 类型库文件路径
    std::string canonPath;      // P24-05: 规范化路径(小写长路径, 用于缓存去重)
    std::string typeLibProjectName;  // P24-04: TypeLib项目名 (VB6工程Name=, 如"VBMANLIB")
    // 账 #305 第50刀 (blade-450 重设计点1): 该 typelib 是否来自命令行 `--typelib` 显式源。
    // typelibSinks_ 只收 fromExplicitTypelib=true 的纯接口 —— 不吃注册/vbp Reference typelib,
    // 避免给本就靠 legacy 跑通的存量工程 (如 IObjectSafety) 误发原生薄 vtable (见 revert)。
    bool fromExplicitTypelib = false;
    // 通用纯 vtable 客户端调用：命令行 `--abi-typelib` 显式提供的真实 ABI 类型库
    // (例如 SDK 原生 COM 接口库)。它的接口签名覆盖同 IID 的 VB 友好投影声明。
    bool fromAbiTypelib = false;
    // VBP Reference=/Object=/ComLib= 载入的类型库（非命令行显式源）。
    // 仅用于给客户端纯 vtable 调用提供 ABI 签名；不参与 typelibSinks_ 服务端薄 vtable。
    bool fromVbpReference = false;

    std::vector<std::unique_ptr<ComInterfaceInfo>> interfaces;
    std::vector<std::unique_ptr<ComCoClassInfo>> coclasses;
    std::vector<std::unique_ptr<ComModuleInfo>> modules;  // P24-04: TKIND_MODULE
    std::vector<std::unique_ptr<ComEnumInfo>> enums;      // Fix 018: TKIND_ENUM
    std::vector<std::unique_ptr<ComRecordInfo>> records;  // TKIND_RECORD (ABI 布局/UB 类型)

    // 按名称查找coclass (不区分大小写)
    ComCoClassInfo* findCoClass(const std::string& name) const {
        std::string lower = name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        for (auto& cc : coclasses) {
            std::string ccLower = cc->name;
            std::transform(ccLower.begin(), ccLower.end(), ccLower.begin(), ::tolower);
            if (ccLower == lower) return cc.get();
            // 也匹配ProgID
            std::string progLower = cc->progId;
            std::transform(progLower.begin(), progLower.end(), progLower.begin(), ::tolower);
            if (progLower == lower) return cc.get();
        }
        return nullptr;
    }

    // 按名称查找接口
    ComInterfaceInfo* findInterface(const std::string& name) const {
        std::string lower = name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        for (auto& iface : interfaces) {
            std::string iLower = iface->name;
            std::transform(iLower.begin(), iLower.end(), iLower.begin(), ::tolower);
            if (iLower == lower) return iface.get();
        }
        return nullptr;
    }

    // P24-04: 按名称查找模块 (不区分大小写)
    ComModuleInfo* findModule(const std::string& name) const {
        std::string lower = name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        for (auto& mod : modules) {
            std::string mLower = mod->name;
            std::transform(mLower.begin(), mLower.end(), mLower.begin(), ::tolower);
            if (mLower == lower) return mod.get();
        }
        return nullptr;
    }
};

// ============================================================
// TypeLib解析器
// ============================================================

class TypeLibParser {
public:
    TypeLibParser(Diagnostics& diag);
    ~TypeLibParser();

    // 按ProgID从注册表加载类型库
    // progId: "Scripting.FileSystemObject" 或 "Scripting"
    // 返回解析结果, 失败返回nullptr
    // silent=true: 不报告"TypeLib not found for ProgID"警告 (用于auto-load常用组件,
    //               用户未显式引用时缺失是预期行为, 不应污染c3-error.log)
    std::unique_ptr<TypeLibResult> loadByProgId(const std::string& progId, bool silent = false);

    // 按类型库文件路径加载
    std::unique_ptr<TypeLibResult> loadByPath(const std::string& tlbPath);

    // 按CLSID从注册表加载
    std::unique_ptr<TypeLibResult> loadByClsid(const std::string& clsidStr);

    // 按TypeLib名称+版本从注册表加载
    // name: "Microsoft Scripting Runtime", version: "1.0"
    std::unique_ptr<TypeLibResult> loadByName(const std::string& name,
                                               const std::string& version = "1.0");

    // 获取已解析的TypeLib缓存
    // C30-11 第十二刀（只给自测开关用）: 按路径子串从缓存里剔掉已加载的类型库。
    // 为什么需要: 只拦 ProgID 预取并不等于「这台机器没有 scrrun」—— wshom.ocx
    // (WScript.Shell) 的类型库会把 scrrun 的 coclass 一并带进来（FileSystemObject 带着
    // 真 CLSID 出现），于是内建兜底永远不触发、开关等于空转。
    void dropCachedClassesByProgId(const std::string& progIdPrefix);

    const std::vector<std::unique_ptr<TypeLibResult>>& cachedResults() const {
        return cache_;
    }

    // 查找已缓存中某个coclass (跨所有已加载TypeLib)
    ComCoClassInfo* findCachedCoClass(const std::string& name) const;

    // C30-11 第七刀: 内建 Scripting Runtime 类名兜底。
    // 机器上缺 scrrun 类型库 (注册表被裁 / 精简系统) 时, `Dim x As FileSystemObject`
    // 会报「用户定义类型未定义」。这里塞一份**只含类名**的合成类型库进缓存:
    // coclass 齐了 9 个名字 (FileSystemObject/Dictionary/Drive/Drives/File/Files/
    // Folder/Folders/TextStream), 默认接口空成员 —— 成员一律走运行期 by-name,
    // 正是内置 FSO/Dictionary 实现 (IDispatch 按名字答) 的绑定口径。
    // 真类型库在时**不会**调用本函数 (见 driver_frontend 的 auto-load 处), 发码零变化。
    void registerBuiltinScriptingTypelib();

    // P242: MSCOMCTL.OCX (MSComctlLib 2.2) 内建兜底 + 自测开关用的剔除。
    // 绝大多数机器上 MSCOMCTL.OCX 并未 regsvr32 注册 (或 CI runner 精简掉), 但 VB6
    // 工程仍在 VBP 的 Object={831FDD16-...} 里声明它; 真库缺失时以本机生成的签名表
    // 合成一份 TypeLibResult, 让 49 个 coclass / 41 个接口 / 42 个枚举全部脱离 OCX。
    void registerBuiltinMscomctlTypelib();
    void dropCachedMscomctlTypelib();

    // b1001: COMDLG32.OCX (MSComDlg 1.2) 内建兜底 + 自测开关用的剔除。
    // CommonDialog 控件本体已由 RTL 原生实现 (vb6forms_ctrl.c); 但无 OCX 的机器上
    // MSComDlg.CommonDialog 类型、ICommonDialog 签名与 7 个 cdl* 枚举仍缺符号,
    // 这里以本机生成的签名表合成一份 TypeLibResult, 让类型库面也完全脱离 OCX。
    void registerBuiltinMsdglTypelib();
    void dropCachedMsdglTypelib();

    // b1002: TABCTL32.OCX (TabDlg 1.1) 内建兜底 + 自测开关用的剔除。
    // SSTab 控件本体已由 RTL 原生实现 (vb6forms_sstab.c); 无 OCX 的机器上
    // TabDlg.SSTab 类型、ISSTabCtl 签名 (含 OLE_HANDLE hWnd -> LongPtr)、
    // 事件源 DSSTabCtlEvents 与 8 个枚举仍缺符号, 这里合成一份 TypeLibResult。
    void registerBuiltinTabdlgTypelib();
    void dropCachedTabdlgTypelib();

    // b1003: MSCOMCT2.OCX (MSComCtl2 2.0) 内建兜底 + 自测开关用的剔除。
    // 对应 Animation / UpDown / MonthView / DTPicker / FlatScrollBar 五个控件
    // (UpDown/MonthView/DTPicker 已有原生 RTL; Animation/FlatScrollBar 目前仍走 OCX 宿主,
    // 但类型库面先对齐)。hWnd 为 OLE_HANDLE -> LongPtr(8 槽), 共 17 枚举/132 成员。
    void registerBuiltinMscomct2Typelib();
    void dropCachedMscomct2Typelib();

private:
    Diagnostics& diag_;

    // TypeLib缓存 (避免重复加载)
    std::vector<std::unique_ptr<TypeLibResult>> cache_;

    // ---- 内部实现 (Windows API) ----

    // 从ITypeLib解析所有类型
    bool parseTypeLib(void* pTypeLib, TypeLibResult& result);

    // 从ITypeInfo解析接口
    std::unique_ptr<ComInterfaceInfo> parseInterface(void* pTypeInfo,
                                                     const std::string& name);

    // 从ITypeInfo解析coclass
    std::unique_ptr<ComCoClassInfo> parseCoClass(void* pTypeInfo,
                                                  const std::string& name);

    // P24-04: 从ITypeInfo解析模块 (TKIND_MODULE)
    std::unique_ptr<ComModuleInfo> parseModule(void* pTypeInfo,
                                                 const std::string& name,
                                                 const std::string& dllPath);

    // Fix 018: 从ITypeInfo解析枚举 (TKIND_ENUM)
    std::unique_ptr<ComEnumInfo> parseEnum(void* pTypeInfo,
                                            const std::string& name);

    // 通用纯 vtable 客户端调用：解析 TKIND_RECORD 并保留字段顺序/偏移/ABI 类型。
    std::unique_ptr<ComRecordInfo> parseRecord(void* pTypeInfo,
                                               const std::string& name);

    // 从FUNCDESC解析方法/属性
    ComMemberInfo parseFuncDesc(void* pTypeInfo, void* pFuncDesc, int index);

    // 从VARDESC解析属性
    ComMemberInfo parseVarDesc(void* pTypeInfo, void* pVarDesc);

    // TYPEDESC → 通用 C ABI 类型文本 (指针/接口/UDT/VT_LPWSTR/枚举别名都还原成真实宽度).
    // 输出示例: int32_t, int32_t*, double, wchar_t*, wchar_t**, CURRENCY*, tagRECT,
    // ICoreWebView2Settings**。该文本只描述平台 ABI，与具体库无关。
    std::string abiTypeOf(void* pTypeDesc, void* pTypeInfo, int depth = 0);

    // 该 ABI 类型文本的字节宽度 (仅用于记录字段布局；未知返回 0).
    static uint32_t abiTypeSize(const std::string& abiType);

    // TYPEDESC → Vb6Type 映射
    // 账 #305 第446刀 (具名类型地基): outNamedType 非空时, 若解析出的是**具名用户类型**
    // (VT_USERDEFINED 命中 TKIND_INTERFACE/DISPATCH/RECORD/ENUM, 或经 VT_PTR/VT_BYREF/
    //  TKIND_ALIAS 递归到那样一枚), 把其原始类型名写进去; 内置标量/String/Object/Variant 留空。
    // Vb6Type 返回值口径一字不变 (具名接口仍 → Object 等), 名字是【额外】信息, 仅供后续
    // 严格 Implements/真 IID 合成接口槽时还原 `As <IfaceName>` 用。
    Vb6Type mapTypeDesc(void* pTypeDesc, void* pTypeInfo, std::string* outNamedType = nullptr);

    // ELEMDESC → ComParamInfo
    ComParamInfo mapElemDesc(void* pElemDesc, const std::string& name, void* pTypeInfo);

    // IID → 字符串
    static std::string iidToString(const uint8_t* iidBytes);

    // ProgID → CLSID → TypeLib路径 (从注册表查找)
    std::string findTypeLibPathForProgId(const std::string& progId);

    // Fix 098: 当前正在解析的 TypeLib 库名 (= VB6 工程 Name=, 如 "VBMANLIB").
    // parseCoClass 里 ProgIDFromCLSID 反查失败时用它拼 "<库名>.<coclass名>".
    // 由 parseTypeLib 在枚举类型前设置.
    std::string currentProjectName_;
};

} // namespace vb6c3