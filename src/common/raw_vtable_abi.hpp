#pragma once
// 通用纯 vtable COM 客户端调用 ABI 元数据。
// 由 TypeLibParser 从任意 TypeLib 的 TYPEDESC/FUNCDESC/TKIND_RECORD 提取，
// 发码层只按 IID + vtable slot 查询；不含任何具体产品/库名特判。

#include <cctype>
#include <cstdint>
#include <string>
#include <unordered_map>
#include <vector>

namespace vb6c3 {

// 位口径沿用 COM PARAMFLAG 子集: 1=in, 2=out, 4=retval, 8=optional
struct RawVtableParam {
    int32_t dir = 1;
    std::string abiType;   // 真实 C ABI 类型，如 int32_t*, ICoreWebView2Settings**, wchar_t*, tagRECT
};

struct RawVtableMethod {
    int32_t slot = -1;
    std::string name;
    bool returnsHresult = false;
    std::string returnAbiType;
    std::vector<RawVtableParam> params;
};

struct RawVtableIface {
    std::string name;        // ABI 类型库里的接口名
    std::string symbolName;  // 源码可见接口符号名（同 IID 的非 ABI 投影声明优先）
    std::string iid;         // 原始 IID 字符串
    std::string baseIid;     // TypeLib 记录的基接口 IID（用于继承链 vtable 合并）
    std::vector<RawVtableMethod> methods;

    const RawVtableMethod* findSlot(int32_t slot) const {
        for (const auto& m : methods) if (m.slot == slot) return &m;
        return nullptr;
    }
};

struct RawRecordField {
    std::string name;
    std::string abiType;
    uint32_t offset = 0;
    uint32_t size = 0;
    std::vector<uint32_t> arrayDims;  // 非空 = 定长数组字段 (元素类型在 abiType)
};

struct RawRecord {
    std::string name;
    std::string vbTypeName;  // 同布局的 VB 声明 record 名（如 tagRECT -> APIRECT）
    std::vector<RawRecordField> fields;
    uint32_t size = 0;
    // 来自 VBP Reference / 自动加载的 TypeLib (非显式/ABI 声明库)。命名统一走
    // vb6_type_<Name> 且不参与同布局配对，避免与 SDK/工程类型串名。
    bool fromReference = false;
};

using RawVtableAbiMap = std::unordered_map<std::string, RawVtableIface>;
using RawRecordMap = std::unordered_map<std::string, RawRecord>;

inline std::string normalizeRawIid(const std::string& iid) {
    std::string n;
    for (unsigned char c : iid) {
        if (c == '{' || c == '}' || c == '-') continue;
        n.push_back(static_cast<char>(std::toupper(c)));
    }
    return n;
}

} // namespace vb6c3