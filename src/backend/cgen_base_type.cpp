// cgen_base_type.cpp - C3 代码生成: 类型映射与常量折叠
// 2026-09-17 从 src/backend/cgen_base.cpp 纯搬移（原第 1155~1536 行，逐行未改）。
// 函数: mapType / mapComType / emitGuidInitializer / mapTypeRef / mapDeclareType / tryEvalConstInt

#include "backend/cgen.hpp"
#include <algorithm>
#include <cstdio>
#include <cctype>
#include <iostream>
#include <functional>
#include <unordered_set>

namespace vb6c3 {

// ============================================================
// 类型映射
// ============================================================

std::string CCodeGen::mapType(Vb6Type type) const {
    // 检查数组标志
    bool isArray = (static_cast<uint16_t>(type) & static_cast<uint16_t>(Vb6Type::Array)) != 0;
    Vb6Type baseType = isArray
        ? static_cast<Vb6Type>(static_cast<uint16_t>(type) & ~static_cast<uint16_t>(Vb6Type::Array))
        : type;

    std::string cType;
    switch (baseType) {
        case Vb6Type::Empty:    cType = "int16_t"; break;   // VB6 Empty = 0
        case Vb6Type::Null:     cType = "int16_t"; break;   // VB6 Null = 1
        case Vb6Type::Integer:  cType = "int16_t"; break;
        case Vb6Type::Long:     cType = "int32_t"; break;
        case Vb6Type::LongPtr: cType = "intptr_t"; break;   // Fix 081e: architecture-width integer
        case Vb6Type::LongLong: cType = "int64_t"; break;   // Fix 084m: 恒 64 位有符号 (不随架构)
        case Vb6Type::Single:   cType = "float"; break;
        case Vb6Type::Double:   cType = "double"; break;
        // Fix 126: Currency = 64bit/10000 (4 位小数) 的**值** —— 与 Date 一样按值语义
        // 映射为 double。此前映射 int64_t(存放大整数), 而表达式与 VARIANT 打包都按
        // 值使用, 于是 `yRange = yRange + CCur(step)` 每步被放大 10000 倍
        // (Charts 2020 坐标轴数字与柱高严重不符)。放大整数只存在于 VT_CY 变体里,
        // 由读取侧除回来 (rtl: vb6_VariantToDouble / vb6_Format 的 vtCurrency 分支)。
        case Vb6Type::Currency: cType = "double"; break;
        case Vb6Type::Date:     cType = "double"; break;    // OLE date
        case Vb6Type::String:   cType = "BSTR"; break;      // wchar_t* wrapper
        case Vb6Type::Object:   cType = "void*"; break;     // IDispatch* → void* for now
        case Vb6Type::Error:    cType = "int32_t"; break;   // SCODE/HRESULT
        case Vb6Type::Boolean:  cType = "int16_t"; break;   // VB6: True=-1, False=0
        case Vb6Type::Variant:  cType = "vb6_VARIANT"; break;   // tagged union
        case Vb6Type::Byte:     cType = "uint8_t"; break;
        case Vb6Type::ULong:    cType = "uint32_t"; break;
        // C3 扩展 (ai/032): 无符号/小整型族。位宽对照 Integer/Long/LongLong,
        // 见 common/types.hpp 的 Vb6Type 注释。恒定位宽, 不随架构。
        case Vb6Type::SByte:    cType = "int8_t"; break;
        case Vb6Type::UInteger: cType = "uint16_t"; break;
        case Vb6Type::ULongLong:cType = "uint64_t"; break;
        case Vb6Type::Void:     cType = "void"; break;
        case Vb6Type::Decimal:  cType = "vb6_VARIANT"; break;   // 用VARIANT兜底
        case Vb6Type::UserDefinedType: cType = "vb6_VARIANT"; break; // 占位, 后续改进
        default:                cType = "vb6_VARIANT"; break;    // 未知/安全兜底
    }

    if (isArray) {
        if (baseType == Vb6Type::Byte) {
            cType = "uint8_t*";  // Byte数组作为原始字节指针
        } else {
            cType = "vb6_SafeArray1D*";  // 数组用SAFEARRAY
        }
    }
    return cType;
}

std::string CCodeGen::mapComType(Vb6Type type) const {
    // COM vtable 方法签名映射 (用于外部COM事件接收器)
    bool isArray = (static_cast<uint16_t>(type) & static_cast<uint16_t>(Vb6Type::Array)) != 0;
    Vb6Type baseType = isArray
        ? static_cast<Vb6Type>(static_cast<uint16_t>(type) & ~static_cast<uint16_t>(Vb6Type::Array))
        : type;
    if (isArray) {
        return "SAFEARRAY*";  // 数组在COM vtable中总是SAFEARRAY指针
    }
    switch (baseType) {
        case Vb6Type::Integer:  return "int16_t";
        case Vb6Type::Long:     return "int32_t";
        case Vb6Type::LongPtr: return "intptr_t";  // Fix 081e
        case Vb6Type::LongLong: return "int64_t";  // Fix 084m: 恒 64 位有符号
        case Vb6Type::Single:   return "float";
        case Vb6Type::Double:   return "double";
        case Vb6Type::Currency: return "double";   // Fix 126: 值语义
        case Vb6Type::Date:     return "double";
        case Vb6Type::String:   return "BSTR";
        case Vb6Type::Object:   return "IUnknown*";
        case Vb6Type::Error:    return "int32_t";
        case Vb6Type::Boolean:  return "int16_t";
        case Vb6Type::Variant:  return "VARIANT";
        case Vb6Type::Byte:     return "uint8_t";
        case Vb6Type::ULong:    return "uint32_t";
        // C3 扩展 (ai/032)
        case Vb6Type::SByte:    return "int8_t";
        case Vb6Type::UInteger: return "uint16_t";
        case Vb6Type::ULongLong:return "uint64_t";
        case Vb6Type::Void:     return "void";
        default:                return "void*";
    }
}

std::string CCodeGen::emitGuidInitializer(const std::string& iidStr) const {
    // 解析 {XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX} 格式
    if (iidStr.size() < 38 || iidStr.front() != '{' || iidStr.back() != '}') return "";
    std::string s = iidStr.substr(1, iidStr.size() - 2);  // 去掉花括号
    // 分割为5个部分
    std::vector<std::string> parts;
    size_t start = 0;
    for (size_t i = 0; i < s.size(); ++i) {
        if (s[i] == '-') {
            parts.push_back(s.substr(start, i - start));
            start = i + 1;
        }
    }
    parts.push_back(s.substr(start));
    if (parts.size() != 5) return "";
    std::string d1 = parts[0];
    std::string d2 = parts[1];
    std::string d3 = parts[2];
    std::string d4 = parts[3] + parts[4];  // 16个hex字符
    if (d1.size() != 8 || d2.size() != 4 || d3.size() != 4 || d4.size() != 16) return "";
    char buf[128];
    snprintf(buf, sizeof(buf), "{0x%s, 0x%s, 0x%s, {0x%s, 0x%s, 0x%s, 0x%s, 0x%s, 0x%s, 0x%s, 0x%s}}",
             d1.c_str(), d2.c_str(), d3.c_str(),
             d4.substr(0,2).c_str(), d4.substr(2,2).c_str(), d4.substr(4,2).c_str(), d4.substr(6,2).c_str(),
             d4.substr(8,2).c_str(), d4.substr(10,2).c_str(), d4.substr(12,2).c_str(), d4.substr(14,2).c_str());
    return std::string(buf);
}

// Fix 107: 按"类型类别"查找符号, 忽略同名的过程/变量.
// Fix 103 允许类型与过程同名; 冲突时类型符号改存 <name>$ty (见 Scope::define /
// SymbolTable::define), 此时通用 symTab_.lookup() 只命中过程符号, 类型判定
// (Class/UDT/Enum/COM) 全部落空 → 回落 "void*"/Variant.
Symbol* CCodeGen::lookupTypeSymbol(const std::string& name) const {
    auto isTypeKind = [](SymbolKind k) {
        return k == SymbolKind::Class || k == SymbolKind::UserDefinedType ||
               k == SymbolKind::EnumType || k == SymbolKind::ComClass ||
               k == SymbolKind::ComInterface || k == SymbolKind::ComModule ||
               k == SymbolKind::ComGlobalNs || k == SymbolKind::Delegate;
    };
    if (auto* s = symTab_.lookup(name)) {
        if (isTypeKind(s->kind)) return s;
    }
    // 模块作用域优先 (类型声明通常是模块级的), lookupLocalByKind 内含 $ty 回退.
    static const SymbolKind typeKinds[] = {
        SymbolKind::UserDefinedType, SymbolKind::EnumType, SymbolKind::Class,
        SymbolKind::ComClass, SymbolKind::ComInterface,
        SymbolKind::ComModule, SymbolKind::ComGlobalNs,
        SymbolKind::Delegate,
    };
    for (SymbolKind k : typeKinds) {
        if (auto* m = symTab_.lookupModuleByKind(name, k)) return m;
    }
    for (SymbolKind k : typeKinds) {
        if (auto* l = symTab_.lookupLocalByKind(name, k)) return l;
    }
    return nullptr;
}

// <vbeclipse>: 只有**声明名**、拿不到 AST 类型引用的发射器（dll/COM 入口的 extern 原型
// 就是：它手上只有符号表的 ParameterInfo）用这一条。实现是把名字合成一次 SimpleTypeRef
// 再走 mapTypeRef —— 故意的，不复制那份映射。
// 为什么要它：`As DemoShape` 这类工程类形参在符号表里被折成 Vb6Type::Variant（类名丢了），
// 于是 dll 入口的 extern 把它写成 vb6_VARIANT，而类模块自己发的定义是 vb6_cls_DemoShape*：
// 同一方法两份原型。调用点照 extern 那份去装箱 ⇒ C2440（实测 cc_demo / itf_via /
// cls_inh / modulemethod 一系）。Fix 184 当年只补了返回类型，形参是同一处毛病。
std::string CCodeGen::cTypeForDeclaredTypeName(const std::string& name) {
    SimpleTypeRef tr(SourceLocation{}, name);
    return mapTypeRef(&tr);
}

// <vbeclipse> <VBFlexGridDemo>: 形参槽的类型名是不是一个**类型化 COM 接口指针**
// (vb6_ComIface_X*)。这里不能用 cTypeForDeclaredTypeName —— mapTypeRef 内的
// 限定名截短 (line 282) 走 `symTab_.lookupModule(shortName)`，只看当前模块，
// 而 TLB 注入的 IOleControl 通常挂在**全局**符号表；调用点侧当前模块查不到，
// mapTypeRef 兜底给 "void*" —— 于是 "形参 C 类型是 vb6_ComIface_X*" 这个真值
// 在 caller 侧被吞了 (CI t2 一次性 dbg210 dump 实测: tn=OLEGuids.IOleControl
// ct=void*, 而 callee proc 签名同一模块那一份是 vb6_ComIface_IOleControl*)。
// 本函数按 "先看截短名, 再看全名, 都试全局 symTab_.lookup 找 ComClass/ComInterface"
// 走，不受当前模块作用域影响，与 callee proc 签名那一份同源。返回非空的
// "vb6_ComIface_<X>*" 表示这个槽收 typed ptr；空串表示不是接口槽。
std::string CCodeGen::cParamTypedComIfaceCType(const ParameterInfo& p) {
    if (p.typeRefName.empty()) return {};
    std::string shortNm = p.typeRefName;
    size_t dotPos = shortNm.find('.');
    if (dotPos != std::string::npos) shortNm = shortNm.substr(dotPos + 1);
    // 三张网都撒: (1) 全局 symTab_.lookup; (2) 当前模块 symTab_.lookupModule
    // (typelib 注入的 ComInterface 常在当前模块作用域, 见 driver_semantics.cpp
    // line 114-188 每个模块分析阶段都 define 一遍); (3) lookupTypeSymbol 的
    // kind-specific 回退。任一路命中 ComClass/ComInterface 就算接口槽。b5f681ed
    // 的 dbg210b 定位到 raw symTab_.lookup 双 miss, 而 callee proc 签名同一
    // typeName 却解出 vb6_ComIface_X* —— 差就差在 mapTypeRef line 286 用的
    // 是 lookupModule (module scope), 不是 lookup (global)。
    Symbol* clsSym = lookupTypeSymbol(shortNm);
    if (!clsSym) clsSym = lookupTypeSymbol(p.typeRefName);
    if (!clsSym || clsSym->name.empty()) clsSym = symTab_.lookupModule(shortNm);
    if (!clsSym && shortNm != p.typeRefName) clsSym = symTab_.lookupModule(p.typeRefName);
    if (!clsSym) return {};
    if (clsSym->kind != SymbolKind::ComClass
        && clsSym->kind != SymbolKind::ComInterface) return {};
    std::string ifaceNm = (clsSym->kind == SymbolKind::ComClass
        && !clsSym->comDefaultIfaceName.empty())
        ? clsSym->comDefaultIfaceName : clsSym->name;
    return "vb6_ComIface_" + cIdent(ifaceNm) + "*";
}

// <vbeclipse>: "这个形参槽在 C 侧收不收类实例指针" 的**唯一**回答处。判定完全走
// cTypeForDeclaredTypeName → mapTypeRef，也就是类模块发定义时用的那一份映射，所以
// 本条与定义侧不可能各说一套（这正是它要修的毛病）。
// 见 cgen_helpers.inc 声明处的注释：只认 vb6_cls_ / vb6_ivref_，其余一律空串。
std::string CCodeGen::cParamClassPtrType(const ParameterInfo& p) {
    // ⚠ Fix <vbeclipse> rev13: 这里**不能**再拿 `p.type` 当资格。判据只有一条，
    // 就是下面 cTypeForDeclaredTypeName(typeRefName)（= 定义侧那份 mapTypeRef）。
    //
    // 原守卫 `p.type != Vb6Type::Variant → return {}` 看似在挡"真 Variant 槽"，
    // 实际上是把**同一个类型名被折成什么 Vb6Type**当成了第二套判据 —— 而这两者
    // 会分叉：semantic_analyzer_typeref.cpp 的 resolveTypeRef 里，
    //   · 名字命中符号表里的 Class/ComClass（工程 .cls，或 --emit-c 类型库**自动加载**
    //     注进每个模块的 Shell32 `Folder` / ScrRun `Dictionary`）⇒ 返回 Object；
    //   · 名字什么都查不到（跨模块的 .ctl，如 ucView）⇒ 落到末尾兜底 Variant。
    // 于是**同名撞车**时（vbeclipse 的 Folder.cls vs 自动加载的 Shell32 Folder coclass）
    // 形参被折成 Object，本函数认不出类槽 ⇒ 表达式实参走 090d 的 `void*` 档，把
    // `vb6_VariantToObjectVal(...)`（即 vb6_ComObject**包装器**）直接当实例交付：
    //   vb6_ucPerspective_CreateFolder((void*)me,
    //       (&(void*){vb6_VariantToObjectVal(vb6_List_Item(...))}), -1, 0);
    // 而被调方声明是 vb6_cls_Folder** —— `(*Folder)->m_FolderId` 于是取到
    // vb6_ComObject.vb6Instance 这个**指针值**当 BSTR，SysAllocString(乱指针) →
    // av read target=0x1308000 / 0xffffffff，崩点漂移（实测 ucPerspective.CreateFolder
    // → vb6_Folder_prop_get_FolderId → vb6_BSTR_Assign → vb6_BSTR_FromBSTR）。
    // 一个形参槽"收不收类实例指针"只该有一个回答处，就是类型名的映射结果；
    // `p.type` 只是那份映射的一个**可能被符号表污染**的旁证，不能拿来定罪。
    //
    // 安全性：`As Variant` → typeRefName "Variant" → mapTypeRef 给 "vb6_VARIANT"；
    // `As Object`/`As Collection`/`As IPictureDisp`/`As Shell32.Folder` → "void*" /
    // "vb6_ComIface_IFolder*" —— 都不以 vb6_cls_ / vb6_ivref_ 开头，仍然返回空串，
    // 行为与改动前逐字节一致。只有"类型名确实映射成类指针"的槽才会多认出来。
    if (p.typeRefName.empty()) return {};
    const std::string t = cTypeForDeclaredTypeName(p.typeRefName);
    // ⚠ Fix <vbeclipse> rev7: 第二个前缀是 "vb6_ivref_" —— **10** 个字符, 原写 11。
    // std::string::compare(pos, len, str) 会拿 t 的**前 len 个字符**去和 str 比, len=11
    // 时是 11 vs 10 ⇒ 恒不相等 ⇒ **所有接口槽都被判成"非类槽"**。实测
    // `Property Set Scheme(New_Scheme As IScheme)` 打出 cls=0, 于是调用点把它装箱成
    // vb6_VARIANT* 送进本该收 vb6_ivref_IScheme* 的槽。
    // 教训(同 Fix 164z 的"别按默认最通用解锁"一族): **长度字面量必须数**,
    // 写错不报错、静默恒假, 比写错判据更难发现。
    if (t.compare(0, 8, "vb6_cls_") == 0 || t.compare(0, 10, "vb6_ivref_") == 0) {
        return t;
    }
    return {};
}

// 账 #305 §B219 (第二百二十刀): 入站实参的**声明档** —— 服务端进门那一趟照着它把 VARIANT
// 换算到形参声明的那一档，于是 cgen_util_dllentry_collect.inc 那 16 处读臂可以继续裸取
// 联合体成员。判据与**那条读臂逐格对齐**(读 lVal 的答 VT_I4、读 dblVal 的答 VT_R8、读
// bstrVal 的答 VT_BSTR、读 pdispVal 的答 VT_DISPATCH)，读整槽的 Variant、取地址的 ByRef、
// 以及那条 if-链兜底臂(枚举/UDT/Date/Currency/Decimal/LongPtr/… —— 它们的 C 存储是不是
// int32_t 还没量过)一律 VB6_ARGVT_SKIP。新增一档之前先量那一档的 C 存储，别在这里猜。
std::string CCodeGen::cDispatchArgVt(const ParameterInfo& p) {
    if (!p.isByVal) return "VB6_ARGVT_SKIP";
    // 工程类/接口槽: 读臂取的是 pdispVal ⇒ VT_DISPATCH (与下面 Object 那一档同一个答案)。
    if (!cParamClassPtrType(p).empty()) return "VT_DISPATCH";
    const Vb6Type t = p.type;   // 刻意**不加** Array 位掩码: 与读臂那条 == 比较逐字同形
    // 账 #305 §11.141 (第一百五十九刀): Boolean 不再借 VT_I4 那一档。
    // 撞见的形态 (`.temp/k160/p1`, `Property Let B(ByVal x As Boolean)`):
    //     o.B = 7   →  服务端槽是 VT_I4 的 7 ⇒ m_B 存 7
    //     n = box.B →   7（真 VB6 要 **-1**：CBool(7) = True）
    // VB6 的 Boolean 真值是 -1 (与本仓 vb6_CBool 同口径)，而 "数值 → Boolean 形参"
    // 在 VB6 里是一次 CBool 换算（非零即 -1）。借 VT_I4 就地透传等于跳过这次换算。
    if (t == Vb6Type::Boolean) return "VT_BOOL";
    // 账 #305 §11.142 (第一百六十刀): Integer/Byte 不再借 VT_I4 就地透传。
    // 撞见的形态 (`.temp/k161/p1`, `Property Let I(ByVal x As Integer)`, 先置 7):
    //     o.I = 40000  →  静默存成 **-25536**；真 VB6 报 **错误 6 Overflow** 且目标不变。
    // 借 VT_I4 等于把那一次收窄换算整段跳过。改成 VT_I2/VT_UI1 后，换算由
    // vb6_ComArgNormalize 做（VariantChangeType 越界答 DISP_E_OVERFLOW，客户端把它
    // 折成 VB 6）；读臂同时改读 iVal/bVal，否则读 lVal 会读到高位的垃圾字节。
    if (t == Vb6Type::Integer) return "VT_I2";
    if (t == Vb6Type::Byte) return "VT_UI1";
    if (t == Vb6Type::Long) return "VT_I4";
    if (t == Vb6Type::Double || t == Vb6Type::Single) return "VT_R8";
    if (t == Vb6Type::String) return "VT_BSTR";
    if (t == Vb6Type::Object) return "VT_DISPATCH";
    return "VB6_ARGVT_SKIP";
}

// 账 #305 §B218 (甲) 腿⑤ 第二格 (第一百三十七刀): 「这一档槽装的是视图薄指针吗」—— 上面那位主人
// 的两档里读视图那一档的唯一出口。前缀知识刻意留在这份文件 (= cParamClassPtrType 的出生地),
// 别处再抄一次字面量就是把「谁认得 vb6_ivref_」这张名单扩大。
bool CCodeGen::clsPtrIsViewSlot(const std::string& clsPtr) const {
    return clsPtr.compare(0, 10, "vb6_ivref_") == 0;  // vb6_ivref_ = 10 个字符
}

// 账 #305 第二百零四刀: 上面那一问的**带名字**那一档 —— 「这一档 C 类型是哪张接口的视图」
// (交回 `vb6_ivref_` 后面那一段，即已 cIdent 过的接口名；认不出 = 空串)。与 legacy 那一位
// 主人 `legacyIfaceNameOfCType` 同形，前缀知识照旧只住这份文件。交付侧 (deliverToClassSlot)
// 与 ByVal 那个适配器都问它，站点再手写一遍 `substr(10, find('*', 10))` 就是把名单扩大。
std::string CCodeGen::ivrefNameOfCType(const std::string& cType) const {
    if (!clsPtrIsViewSlot(cType)) return {};
    std::string t = cType;
    if (!t.empty() && t.back() == '*') t.pop_back();   // vb6_ivref_I* → vb6_ivref_I
    return t.substr(10);
}

// 账 #305 第一百八十八刀: `vb6_iface_` 前缀的**唯一比较点** (上面 V1 那条哨兵钉的就是这一处)。
// 「这枚 C 类型是不是 legacy 接口视图」这一问从此只有这一个答案；形参槽、返回槽、值聚合判据
// 三处读者都调它。
static bool isLegacyIfaceCType(const std::string& cType) {
    return cType.compare(0, 10, "vb6_iface_") == 0;  // vb6_iface_ = 10 个字符
}

// 账 #305 第一百八十八刀: 「这一档返回类型是不是值聚合」= 不许 `= 0`、必须 `{0}` 零初始化。
// 名单两档: UDT (`vb6_type_`) ∪ legacy 接口视图 (`vb6_iface_`)。局部变量那条路早就是 `{0}`
// (cgen_localdecl.cpp)，此前只有**过程返回槽**漏了视图这一档 ⇒ cl C2440。
bool CCodeGen::cTypeIsValueAggregate(const std::string& cType) {
    return cType.compare(0, 9, "vb6_type_") == 0 || isLegacyIfaceCType(cType);
}

// 账 #305 第一百八十八刀: 返回类型若是 legacy 接口视图，交回接口名 (认不出 = 空串) ——
// 返回槽要进 knownIfaceVars_ 那张名册，否则 `Set <函数名> = <实例>` 会把视图当类槽发
// (`vb6_cls_<I>* __clsold = vb6_ret_X;` = C2440)。前缀知识仍只住这份文件。
std::string CCodeGen::legacyIfaceNameOfCType(const std::string& cType) {
    if (!isLegacyIfaceCType(cType)) return {};
    return cType.substr(10);
}

// 账 #305 第一百八十九刀: 接收者是**表达式**时的按值适配器名 —— 唯一出口。
// 铸的人 (cgen_iface_vtbl.cpp) 与问的人 (调用点) 都走这里, 别各自拼一遍。
std::string CCodeGen::legacyIfaceSlotCallFn(const std::string& ifaceName,
                                          const std::string& field) const {
    return "vb6_iface_" + cIdent(ifaceName) + "_call_" + field;
}

// 账 #305 第一百七十二刀 站B: 「这一档形参槽收不收 legacy 接口的**视图值**」(交回声明名,
// 认不出 = 空串)。上面那位主人刻意只认 vb6_cls_ / vb6_ivref_ 两档 ⇒ legacy 的 `vb6_iface_<I>`
// 值结构体在它那儿是"不是类槽"，调用点于是把裸实例直交 (实测 Ray.vbp 四枚类各一发 C2440:
// `vb6_RayTrace_CalculateHitColor(Objects, me, …)` 对着 `vb6_iface_RayTraceable TargetObj`)。
// 交回的是 **VB 声明名** (与 `Set <视图> = <实例>` 那三臂喂 legacyIfaceWrapFn 的入参同一形状)，
// 前缀知识照旧只住这份文件。
std::string CCodeGen::cParamLegacyIfaceSlotName(const ParameterInfo& p) {
    if (p.typeRefName.empty()) return {};
    const std::string t = cTypeForDeclaredTypeName(p.typeRefName);
    if (!isLegacyIfaceCType(t)) return {};
    std::string nm = p.typeRefName;
    const size_t dot = nm.rfind('.');
    if (dot != std::string::npos) nm = nm.substr(dot + 1);
    return nm;
}

// 账 #305 §B218 第一百四十刀: 「这枚目标表达式是不是一个**可寻址的数组元素槽**」—— 唯一出口。
// VB6_SA_AT(<元素档>, <数组>, <下标>) 是 RTL 里唯一产出左值的函数式宏 (Fix 113f 定的口径,
// ByRef 实参那一族早就按它取址)，所以「带括号 = 函数调用 = 非左值」那条老判据对它不成立。
// 交回的是宏的第一个实参 (= 元素 C 档，类数组是 void*)，发码那一处靠它落地址临时量；
// 认不出来一律交空串 = 维持今天那条裸拷贝。前缀知识同 `clsPtrIsViewSlot` 一样留在这份文件。
std::string CCodeGen::classArraySlotElemType(const std::string& target) {
    static const std::string pre = "VB6_SA_AT(";
    if (target.compare(0, pre.size(), pre) != 0) return std::string();
    const size_t comma = target.find(',');
    if (comma == std::string::npos || comma < pre.size()) return std::string();
    std::string ty = target.substr(pre.size(), comma - pre.size());
    const size_t b = ty.find_first_not_of(" \t");
    const size_t e = ty.find_last_not_of(" \t");
    if (b == std::string::npos) return std::string();
    ty = ty.substr(b, e - b + 1);
    // 视图那一档的元素槽走的是接口主人 (emitIvrefQiSet)，不归本问句管。
    if (clsPtrIsViewSlot(ty)) return std::string();
    return ty;
}

// 账 #305 §B218 (甲) 腿⑤ 第一百四十刀: 「mapTypeRef 交回来的这一档是不是**本工程类的指针**」——
// 出厂那一站的两档 (标量字段 / 数组元素) 共用这一问，别各抄一遍形状。答案要长成
// `vb6_cls_<类>*` (单个 *、中间无空格)：`As Object` 是 void*、`As Variant` 是整枚槽、
// 外部接口是 vb6_ComIface_* ⇒ 一律交空串 = 维持今天的"不动"。
std::string CCodeGen::projectClsStructOfCType(const std::string& cType) {
    static const std::string prefix = "vb6_cls_";
    if (cType.size() <= prefix.size() + 1) return std::string();
    if (cType.compare(0, prefix.size(), prefix) != 0) return std::string();
    if (cType[cType.size() - 1] != '*' || cType.find(' ') != std::string::npos) return std::string();
    return cType.substr(0, cType.size() - 1);
}

// 账 #305 §B218 (甲) 形A (第一百四十四刀): 被调方那一格发成 `(*<名>)` 时, **这一格是谁的**。
// 名册 procClassFormals_ 只登记形参名, 而 ByRef 工程类形参在 C 侧是 `vb6_cls_X** 名`、
// 站点拿到的 target 文本是 `(*名)` —— 按名查表那两问 (inferClassTypeOfExpr / knownClassVars_)
// 都答不出这一格 ⇒ 出参槽的覆写与置空三形落到主人外面裸写 (第一百三十九刀量到的那一格)。
// 这一问就是补那一个缺口: 命中的那一格**由调用方持有那一枚引用** (桥的另一头), 所以
// 覆写要退旧、置空要退旧且清槽 —— 与第一百三十九刀⑤栏那句代理读数「落回调用者并当场退旧」同一条口径。
std::string CCodeGen::classOfProjectRefOutSlot(const std::string& target) {
    if (target.size() < 4) return std::string();
    if (target.compare(0, 2, "(*") != 0 || target[target.size() - 1] != ')') return std::string();
    const std::string inner = target.substr(2, target.size() - 3);
    if (inner.empty() || inner.find(' ') != std::string::npos
        || inner.find('(') != std::string::npos) {
        return std::string();
    }
    const std::string lower = Symbol::toLower(inner);
    if (!procClassFormals_.count(lower)) return std::string();
    auto it = knownClassVars_.find(lower);
    return it == knownClassVars_.end() ? std::string() : it->second;
}

// 账 #305 §B218 (甲) 形A (第一百四十四刀): 「这一枚实参**持有**它交出去的那一枚引用吗」——
// 答真是「把它的地址直接交给被调方」的唯一前提：被调方那一发写回会**退掉这一格原来的那一枚**，
// 所以这一格必须先握着它 (P1 口径: 谁写谁付、谁握谁退)。
//   成立 = 本过程局部 / 模块级 / 类字段 —— 三档都由 腿②/腿③ 各持一枚 (第一百三十、一百四十刀定的账)；
//   不成立 = **ByVal 工程类形参**：procClassFormals_ 的名册理由写死了「没人 claim 过它」
//            (`cgen_state.inc` 那句注释)，退旧 = 拆调用方还在用的实例 = 过退 ⇒ 继续走临时量，
//            写回丢掉是**有意的**，不是漏；
//   不成立 = `me` 与默认实例类名 —— 都不是可以被被调方写回的变量 (VB6 里 `Foo Me` 那一形
//            被调方 `Set p = …` 不落回调用者)；
//   不成立 = 交付要被 deliverToClassSlot 改写的那两形 (Variant / 包装器槽) —— 站点另问，
//            那一族的口径归 §B187 待拍，本刀不吃。
bool CCodeGen::argHoldsProjectRefInOwnSlot(const std::string& ident, const std::string& clsPtr) {
    if (ident.empty() || clsPtr.empty()) return false;
    if (clsPtrIsViewSlot(clsPtr)) return false;
    if (ident.find('(') != std::string::npos || ident.find(' ') != std::string::npos
        || ident.find('.') != std::string::npos) {
        return false;   // 只认**裸标识符**：带括号的那一形是调用 / 宏展开出来的地址，不是槽
    }
    const std::string lower = Symbol::toLower(ident);
    if (lower == "me") return false;
    if (procClassFormals_.count(lower)) return false;
    if (!defaultInstanceClassName(ident).empty()) return false;
    auto it = knownClassVars_.find(lower);
    if (it == knownClassVars_.end()) return false;
    return cTypeForDeclaredTypeName(it->second) == clsPtr;
}

// 账 #305 §B218 (甲) 腿⑤ 第三格 (第一百四十六刀): 「这一枚**数组变量**握着的元素是不是工程类实例」——
// 载体销毁那一族 (`Erase` / `ReDim` 不带 Preserve) 唯一的那一问。交回 `vb6_cls_<类>` (单个 * 已被
// 剥掉)，认不出交空串 = 维持今天的"不动"。三道闸一道都不能少：
//   1) 只认**裸名** —— `arrayClassElemTypes_` 这张表就是按裸名登记的 (Fix 192 的口径: 点链成员链的
//      键与访问侧对不上，猜错比不猜更坏)，`obj.Field` / `VB6_SA_AT(...)` 那一形今天答不出来；
//   2) 表里那个类名必须真是**本工程的类模块** (`isProjectClassName`) —— RTL/typelib 里
//      `typedef vb6_ComIface_Font vb6_cls_StdFont;` 那一族也有 `vb6_cls_` 的痕迹，但没有类模块去
//      发 `vb6_cls_StdFont_Release`，按它发码就是调一个不存在的出口；
//   3) 形状问句 `projectClsStructOfCType` —— `As Object` 是 void*、`As Variant` 是整枚槽、
//      外部接口是 vb6_ComIface_* ⇒ 一律空串。
std::string CCodeGen::classOfArrayCarrier(const std::string& name) {
    if (name.empty()) return std::string();
    if (name.find_first_of(".() ,") != std::string::npos) return std::string();
    auto it = arrayClassElemTypes_.find(Symbol::toLower(name));
    if (it == arrayClassElemTypes_.end()) return std::string();
    if (!isProjectClassName(it->second)) return std::string();
    return projectClsStructOfCType(cTypeForDeclaredTypeName(it->second));
}

// 账 #305 §B218 (甲) 腿⑤ 第五格 (第一百四十九刀): 「这一枚载体是**多维**的吗」—— 销毁那一族的
// 发码主人挑出口用的唯一一问。表按代码顺序更新 (`cgen_redim.cpp` 每走过一发 ReDim 就写一次),
// 查不到 = 当一维 (= 今天的形状)。这一问只许住在主人那一侧: 站点若自己判维度,
// 「1D 读法套 ND 载体」那处交错型就又长出一位主人 (步长错位 = 拆错布局)。
bool CCodeGen::carrierIsMultidim(const std::string& name) {
    if (name.empty()) return false;
    auto it = arrayDimCounts_.find(Symbol::toLower(name));
    return it != arrayDimCounts_.end() && it->second > 1;
}

// <vbeclipse>: 这个名字是不是**本工程的一个类/窗体模块** —— 它的 prop_let_/prop_set_/
// 成员函数真的会被发出来。判法 = 名字命中"本模块 ∪ 驱动下发的其它模块", 且
// mapTypeRef 把它映射成 vb6_cls_* (与 cParamClassPtrType 同一口径)。
// 为什么不能只查符号表: stdole.StdFont / Font / IPicture 这些在 RTL/typelib 里也有
// "类"的痕迹 (RTL 侧就有 `typedef vb6_ComIface_Font vb6_cls_StdFont;`), 但它们**没有**
// 类模块去发 prop_let_ 定义, 按类实例发码等于调一个不存在的函数 ⇒ LNK2019
// (实测 Charts 2020 四个 UserControl 的 `Property Set Font`: vb6_StdFont_prop_let_* 全无定义)。
bool CCodeGen::isProjectClassName(const std::string& name) {
    if (name.empty()) return false;
    const std::string lk = Symbol::toLower(name);
    bool isModule = Symbol::toLower(moduleName_) == lk;
    if (!isModule) {
        for (const auto& m : externalModules_) {
            if (Symbol::toLower(m) == lk) { isModule = true; break; }
        }
    }
    if (!isModule) return false;
    return cTypeForDeclaredTypeName(name).compare(0, 8, "vb6_cls_") == 0;
}

// <vbeclipse>: 把一个实参**交付**给 cParamClassPtrType 认出来的类槽。规则只有一条：
// 实参在 C 侧已经是 vb6_VARIANT 值 (晚绑定取回来的对象、属性读结果…) 就先剥出
// IDispatch 再换实例指针；其余一律原样直传 —— 类变量的 C 值本来就是 vb6_cls_X*，
// Nothing 是 NULL，加一层强制转换只会把真正的类型错配 (接口薄指针喂给类槽) 变成
// 静默的坏指针。不套 boxToVariant：那是"目标槽收 VARIANT"时才有的动作。
std::string CCodeGen::deliverToClassSlot(const std::string& clsPtr,
                                        const std::string& argVal,
                                        const ASTNode* actual) const {
    // 账 #305 第二百零四刀: 槽那一档是**接口视图薄指针**时，交进去的必须是视图，不是实例基址。
    // 裸着交 (= 今天的样子) 让被调方 `s->vt->…` 读到结构体首字段 (那枚计数头) = 拿整数当
    // vtable (VbEclipse ucPerspective.SetScheme 六发实测 rc=139，而 cl 只报 C4133 警告、
    // 压根不进 c3-error.log ⇒ 一声不响)。形状只许问一位主人 ivrefInstanceViewExpr (与 Set
    // 那两站同一个答案)。
    // 只放开「实参自己交出那一枚引用」的形状 = `New <类>`: 站点那头的交回腿
    // (registerClassArgRefHandback 的视图档 `tmp->vt->Release(tmp)`) 退的正是这一枚，
    // 计数当场平了。
    if (!clsPtr.empty() && clsPtrIsViewSlot(clsPtr) && actual) {
        const std::string ivName204 = ivrefNameOfCType(clsPtr);
        if (ivName204.empty()) return argVal;
        if (actual->kind == ASTNodeKind::NewExpr) {
            return ivrefInstanceViewExpr(ivName204, argVal, false);
        }
        // 账 #305 第二百零五刀: **借来的实例** (裸类变量) 也铸视图，走主人 nullable 那一档 ——
        // 它可能就是 Nothing，而 `&NULL->__iv_I` 算出来是一枚**非空**野地址 (D22-10)。
        // 站点那头由 registerClassArgRefCopyIn 的视图档先付一枚、交回腿再退一枚，净 0。
        // 只认**裸标识符**：调用/属性读那一形在这里再走主人会把那个过程**调两遍** (三目两侧
        // 各一次求值)，而且它带的对价归移交那条问句管，不归本刀。
        if (actual->kind == ASTNodeKind::IdentifierExpr) {
            const std::string actCls205 = inferClassTypeOfExpr(*actual);
            if (!actCls205.empty() && !projectClassNameOf(actCls205).empty()) {
                return ivrefInstanceViewExpr(ivName204, argVal, true);
            }
        }
        return argVal;   // 借来的**视图** (视图变量) 值本来就是那枚薄指针，原样交
    }
    if (!clsPtr.empty() && clsPtr.compare(0, 8, "vb6_cls_") == 0 && isVariantSlot(argVal, nullptr)) {  // P1.3: ast 不可得 (argVal 为形参)
        return "(" + clsPtr + ")vb6_ComObject_GetInstance("
               "vb6_VariantToObjectVal(" + argVal + "))";
    }
    // 账 #305 §B187 装箱腿的读者②: 实参是一枚**装箱过的泛对象变量** (void* 槽里现在
    // 装的是 vb6_ComObject 包装器) 时也必须剥回裸实例 —— C 里 void* 喂给 vb6_cls_X*
    // 形参不报错 (隐式转换)，把包装器当实例用就是静默的坏指针。判据问 varHoldsComWrapper
    // (唯一那张登记表)，与 Fix 179b / Is 那一站同一个问句。
    if (!clsPtr.empty() && clsPtr.compare(0, 8, "vb6_cls_") == 0 && varHoldsComWrapper(argVal)) {
        return "(" + clsPtr + ")" + unwrapComVarExpr(argVal);
    }
    // 晚绑定取回来的**对象**交进类槽: `vb6_ComCall(…)` / `vb6_ComGetProp(…)` 交回的是
    // 堆上 VARIANT*(变体结果), 原样落进 `vb6_cls_X*` 临时量 = 把整枚 VARIANT 当实例读
    // (首字段当 vtable、Text 读成空、key 读成 Empty)。对象档孪生 (ComCallObject /
    // ComUnpackObject) 实参表完全一致, 只多"剥出 IDispatch 再换实例"这一步。
    // 换形交给 comObjectRefFromCallExpr —— 与 Set / With 那两站同一句口径, 这里不另抄名单。
    // 实测 tests/ucTreeView ClsTreeExplorer.OpenPath:
    //   `cTVP_NodeExpand N.Childs(i)` 的实参临时量收的是 `vb6_ComCall(…,"Item",…)`,
    //   被调方 `GetPathFromIDList(Node.key)` 读到 Empty ⇒ FindFiles("") 直接退出,
    //   `C:\` 节点一颗子节点都没长出来 ⇒ "Open Cursors folder" 只停根节点、对话框文本为空
    //   (真 VB6 是展开 `C:\Windows\` 并给出 `C:\Windows\Cursors`)。
    return comObjectRefFromCallExpr(argVal);
}


// 账 #305 §B187 第五腿 = ByRef 泛对象形参那一座桥。第八十四刀只接了 ByVal 那一档
// (`ByVal p As Object` 收到裸实例时在实参位装箱)，因为 ByRef 那一路 C 侧是 `void**`:
// 落一枚临时就把被调方的写回整个丢了，所以它欠的不是一个 if 而是一座桥 ——
//   · 调用前: 把实参那枚**裸工程类实例就地装箱进它自己的槽** (实参地址原样交给形参，
//     被调方 `Set p = Nothing` 与 `Set p.Prop = …` 那两形都照常落回调用方这一格);
//   · 调用后: 槽里的值若还是我们那族包装器就剥回裸实例 (被调方换成别的实例也照剥，
//     换出去的那一枚由这里 Release 收回)，外部 IDispatch / NULL 一律原样留着。
// 两端都只许问**运行期的值**「这枚指针是不是包装器」= 新 RTL 出口 vb6_ComObject_IsBoxed。
// 为什么这里不能按名字问登记表 (§B187 第三腿那三处读者的老路子): 值刚被**另一个过程**
// 的 Set 语句改过，而那张表只由本过程的 Set 站写 —— 它压根没听说过形参。
// 为什么装箱只许问运行期还要留负条件: 泛对象槽里装的可能是控件 HWND (`Set <槽> = <控件名>`
// 那条路交的就是 vb6_hwnd_*)，而往一枚 HWND 上跑 FromBorrowedInstance 的 __comObj 回填
// = 拿窗口句柄当地址写 = 内存损坏 (第八十三刀那条负条件的同一族)。
// 发码只有这一处 (哨兵 check_object_slot_boxing 钉死): 站点只许调本函数，别处不许再抄。
bool CCodeGen::bridgeByRefLateSlotArg(const ParameterInfo& p, const std::string& slot,
                                      const ASTNode* actualAst) {
    if (slot.empty() || !actualAst) return false;
    if (p.isByVal) return false;
    /* Me 是只读的 this 指针，不是可写回调用方的普通变量槽。将它就地装箱会
       把 me 改成临时 vb6_ComObject 包装器：调用后的字段写入落到包装器上，
       且包装器随调用释放后回调持有悬空指针。这里保持原始 me 指针传址。 */
    if ((actualAst->kind == ASTNodeKind::IdentifierExpr
         && Symbol::toLower(static_cast<const IdentifierExpr&>(*actualAst).name) == "me")
        || actualAst->kind == ASTNodeKind::MeExpr)
        return false;
    if (cParamLateSlotType(p).empty()) return false;   // 形参声明档: 与 ByVal 那一腿同一把尺
    // 只有"实参自己那枚槽是工程类类型的左值"才桥得起来:
    //   · 泛对象变量 (`Dim v As Object`) 里装的本来就是交换档，剥回去等于把装箱腿
    //     (§B187 第二腿) 写进槽里的那份答案拆掉;
    //   · 非左值实参在站点上游就走复合字面量那一支了，传不到这里 (站点在 `&<名字>` 那一支)。
    const std::string cls = inferClassTypeOfExpr(*actualAst);
    if (cls.empty() || !classHasCoClassDesc(cls)) return false;
    const std::string cty = cTypeForDeclaredTypeName(cls);
    if (cty.compare(0, 8, "vb6_cls_") != 0) return false;
    if (slot.find("vb6_hwnd_") != std::string::npos
        || slot.find("vb6_form_ctrl_") != std::string::npos) return false;
    const std::string ask = "vb6_ComObject_IsBoxed((void*)" + slot + ")";
    // 装箱交回 NULL 时**不许**覆盖这枚槽: 那是把一枚活对象打成 Nothing (装箱腿那条
    // "查不中 desc 一律不装箱"的判据在桥上同样成立，这里再兜一层)。
    const std::string boxTmp = "_vb6_latebox" + std::to_string(tempCounter_++);
    c_.addPending("if (!" + ask + ") { void* " + boxTmp
        + " = vb6_ComObject_FromBorrowedInstance(vb6_FindCoClassDesc(\"" + cls
        + "\"), (void*)" + slot + "); if (" + boxTmp + ") " + slot + " = (" + cty + ")" + boxTmp + "; }");
    const std::string unboxTmp = "_vb6_lateunbox" + std::to_string(tempCounter_++);
    c_.addPostLine("{ void* " + unboxTmp + " = (void*)" + slot + "; if (vb6_ComObject_IsBoxed("
        + unboxTmp + ")) { " + slot + " = (" + cty + ")vb6_ComObject_GetInstance(" + unboxTmp
        + "); vb6_ReleaseObject(&" + unboxTmp + "); } }");
    return true;
}

// 账 #305 §B187 第四腿: 「这个形参槽是不是泛对象槽 (void* 里该装 IDispatch*)」。
// 与 cParamClassPtrType 一样只问定义侧那份映射, 见声明处注释。
std::string CCodeGen::cParamLateSlotType(const ParameterInfo& p) {
    if (p.typeRefName.empty()) return {};
    if (Symbol::toLower(p.typeRefName) != "object") return {};
    return cTypeForDeclaredTypeName(p.typeRefName) == "void*" ? "void*" : std::string();
}

// 账 #305 §B216 格①: 「这一枚 RHS 文本自己就是行内 New 出来的工程类实例?」—— 类名从
// `(vb6_cls_<X>_New())` 那一形读出, 认不出交空串。判据原来手抄在 Set 站点里 (Fix 179a),
// 搬进这一处之后**只有一份**: 站点与装箱腿再也不会对同一形各答一次。
static std::string inlineNewClassOf(const std::string& argVal) {
    if (argVal.size() <= 16 || argVal.compare(0, 9, "(vb6_cls_") != 0
        || argVal.compare(argVal.size() - 7, 7, "_New())") != 0) return std::string();
    const std::string bare = argVal.substr(9, argVal.size() - 16);
    for (char ch : bare) {
        if (!std::isalnum(static_cast<unsigned char>(ch)) && ch != '_') return std::string();
    }
    return bare;
}

// 账 #305 §B187 装箱腿的唯一发码处 —— Set 那一站 (目标槽 / **Variant** 槽 = §B216 格②) 与实参
// 那两站 (形参槽) 都问这一句, 四处不许各抄一份负条件。为什么这一格欠着 (第八十二刀三条实测读数, 台账 §B187):
//   H = Type=DLL 的驱动实测 result=42000 —— 早绑定那半 42 对, 晚绑定那半 0。
//     `Set v = o` 发成裸指针赋值 `v = o;  /* Set */` 后，槽里是一枚
//     `vb6_cls_X*`，首字段 __comObj 被 vb6_ComIsDispatchable 当 vtable 读 → 判否
//     → GetIDsOfNames 给 DISPID_UNKNOWN → **静默空答** (不崩, 但值永远是 0)。
//   I = Type=Exe 那台把同一枚槽交给真外部 COM 的实参位 (Dictionary.Add) 直接
//     0xC0000005 —— 与工程类型无关，是"裸实例指针越过 IDispatch 边界"那一族。
// 所有权 (§B216 之后这一问也由本函数一处答): RHS 是**行内 New** 那枚刚造出来的实例时,
// 调用方把销毁权交出去 ⇒ 用 ownsInstance=1 的拥有型 FromInstance (Fix 179a 那一档, 原来写在
// Set 站点里, 现在搬到这里); RHS 是**别人已有的实例** (类变量/字段/形参/返回槽) 时, 销毁权还
// 留在宿主 ⇒ 必须用 ownsInstance=0 的借用型 —— 用前者会让客户端 Release 到 0 时把宿主还在用
// 的实例拆掉。
// desc 判据与表外那一档 (§B216 读数 X + 第一百一十九刀本机 A/B 定的口径): 闸门 = classHasCoClassDesc,
// 名单由 driver 与建表那侧同一条 Symbol::isCoClassTableEntry() 扫出。第一百一十八刀量出来的是
// **同一问两个答案**: 行内 `New` 那一臂**不问表**就把包器发出去 (运行期 vb6_FindCoClassDesc 落空
// ⇒ vb6_ComObject_FromInstance:494 交回 NULL ⇒ 槽里是 Nothing), 而变量那一臂**先问表**、查不中
// 就退回原样 (`Set mOA = a;` 那种裸赋值)。本函数把两臂收在一处: 在表 ⇒ 交包装器 (New 那一形交
// 拥有型, 其余交借用型); 表外 ⇒ **两臂都交原样** (第八十三刀那句「宁可不动」照旧作数)。
// ⚠ 台账 #443 当初把坏法归一写成「交 Nothing」(理由是运行期现成口径), 本刀开工前的本机 A/B
// (尺 .build/k842_ab.py, BASE=.build/C3_k117.exe × 478 份清单输入) 把它**推翻**了。两处实测的是
// **发码移动** (后果由那一行直接读出, 没跑真编):
//   ① tests\VBFlexGridDemo\VBFlexGridDemo.vbp 的 `vb6_VTableHandle_SetVTableHandling(me, 1)` 一族
//     8 行 —— 实参那一站交的是**表外类**的 `me`, 换成 Nothing 就是让 #176/#180 钉着的那一路
//     从此收不到宿主 (VTable 换表整族静默不干活)；
//   ② tests\b190_scope\B190.vbp 的 `Thing = a;` —— 目标那枚是模块级**typed** 字段 (Private Thing
//     As B190A), 只因为另一个过程把同名形参声明成 As Object 就进了 lateBoundSlotTarget 的答案
//     (#408 那一族按名漏答案的镜像), 交 Nothing 就是往 `vb6_cls_B190A*` 里写 NULL ⇒ P5 那一读定崩。
// 结论: 表外那一档不归本刀定 (它欠的是「要不要给这类模块 mint 一枚最小 COM 档」那句口径 = #407
// 同一条), 本刀只把**问句与发码**收成一处。语料承面 0 处 (真语料 1367 份 .cls 全带 MultiUse/
// SingleUse/Instancing 那一档, 尺 .build/k827_census.py) ⇒ 归一本身不改任何已经编得过的工程。
// 负条件 (宁可不动，也不把好产物改坏):
//   · 值自己就是一枚装着包装器的泛对象变量 (varHoldsComWrapper) = 槽 → 槽,
//     里面已经是 IDispatch 档, 再套一层会把包装器的 vtable 字段当 __comObj 回填
//     ⇒ 当场把包装器改坏;
//   · 值里带 vb6_VariantToObjectVal / vb6_ComObject_GetInstance
//     = 上面那一站刚从槽里剥出来的**已经是** IDispatch/宿主指针, 同上一条;
//   · cExprIsVariant(值) = 还是枚槽，交回 Variant 那一路处理。
//   · 控件那一族必须留在闸门外: 窗体上的子控件 (含工程内 UserControl) 在 C 侧的值是
//     **HWND** (`vb6_hwnd_<名>` / `vb6_form_ctrl_<窗体>_<名>()`)，而 Fix 112 又把 UC
//     控件名登记进 knownClassVars_ (名字 → .ctl 模块名) —— 只看类名就会把句柄当
//     `vb6_cls_ucX*` 交给 FromBorrowedInstance，而它头一件事是 `*(void**)instance`
//     回填 __comObj ⇒ 往窗口句柄那个数当地址写 ⇒ 内存损坏。
//     实测探针 (.build/k88_uc_probe.py: 复制 tests/Charts 2020/ucChartBar 后在 Form1
//     里加 `Set oBox = ucChartBar1`)：base/new 都发 `oBox = vb6_hwnd_ucChartBar1` ——
//     挡下它的是 desc 闸门 (.ctl 头里只有 `Begin VB.UserControl`，没有 CLASS 的
//     MultiUse 块 ⇒ UC 不进 coclass 表)。这条不把那个巧合当依据，句柄形状显式钉死。
std::string CCodeGen::boxIntoLateSlot(const std::string& argVal, const ASTNode* argAst) const {
    if (argVal.empty()) return argVal;
    // 行内 `New` 那一形: 类名与所有权都从这枚**文本**里读 (RHS 是 NewExpr 时
    // inferClassTypeOfExpr 压根不认 —— 它没有 NewExpr 那一支)。
    const std::string newCls = inlineNewClassOf(argVal);
    if (newCls.empty() && !argAst) return argVal;
    if (varHoldsComWrapper(argVal)) return argVal;
    const bool valueIsHostHandle =
        argVal.find("vb6_hwnd_") != std::string::npos
        || argVal.find("vb6_form_ctrl_") != std::string::npos;
    const bool valueAlreadyUnboxed =
        argVal.find("vb6_VariantToObjectVal") != std::string::npos
        || argVal.find("vb6_ComObject_GetInstance") != std::string::npos;
    if (valueIsHostHandle || valueAlreadyUnboxed || isVariantSlot(argVal, nullptr)) return argVal;  // P1.3: ast 不可得 (argVal 为形参)
    const std::string boxCls = !newCls.empty() ? newCls : inferClassTypeOfExpr(*argAst);
    if (boxCls.empty()) return argVal;
    // 表外那一档 (工程类不占运行期 coclass 表那行) 交**原样** —— 两臂现在连这一档也是同一个答案,
    // 而这一档不由本刀定 (第八十三刀「宁可不动」那句还作数; 归一之前它是两臂唯一的分歧所在)。
    if (!classHasCoClassDesc(boxCls)) return argVal;
    // 交回包器那一句的形状与 179a 原来在站点里拼的**逐字节相同** (剥掉 New 那层外层括号) ——
    // 语料里 33 处 `Set <泛对象槽> = New <带档工程类>` 靠这一条不许移动。
    const std::string inst
        = newCls.empty() ? argVal : argVal.substr(1, argVal.size() - 2);
    if (!newCls.empty()) {
        return "(void*)vb6_ComObject_FromInstance(vb6_FindCoClassDesc(\"" + boxCls
             + "\"), (void*)" + inst + ")";
    }
    return "(void*)vb6_ComObject_FromBorrowedInstance(vb6_FindCoClassDesc(\"" + boxCls
           + "\"), (void*)" + inst + ")";
}

// <vbeclipse> rev7: 配套 cParamClassPtrType 的**落临时**侧 —— ByRef 类形参收到
// 右值实参 (函数调用/属性读) 时, `&(vb6_ComObject_GetInstance(...))` 是 C2102
// (& 右值), 必须先落一个类型正确的局部再取址。
// 临时名从 C 类型名里**只取标识符字符**并去掉尾随 '*' —— `vb6_ivref_IScheme*`
// 直接截断会得到带 '*' 的变量名 (C2065), 所以逐字符过滤而不是 substr。
std::string CCodeGen::classSlotTempName(const std::string& clsPtr, int idx) const {
    std::string ident;
    for (char ch : clsPtr) {
        if (std::isalnum(static_cast<unsigned char>(ch)) || ch == '_') ident += ch;
    }
    return "vb6_argtmp_" + ident + "_" + std::to_string(idx);
}

std::string CCodeGen::mapTypeRef(ASTNode* typeRef) {
    if (!typeRef) return "vb6_VARIANT";  // 未指定类型 = Variant

    switch (typeRef->kind) {
        case ASTNodeKind::SimpleTypeRef: {
            auto& simple = static_cast<SimpleTypeRef&>(*typeRef);
            // Fix 010: VB6 As Any (Declare语句) → C void*
            // Any在VB6中仅用于Declare语句的参数, 表示"任意类型指针"
            if (simple.name == "Any" || simple.name == "any") {
                return "void*";
            }
            // Fix 010: VBA.库前缀 (如 VBA.ErrObject, VBA.Collection) — 去除前缀
            std::string typeName = simple.name;
            if (typeName.size() > 4 && typeName.compare(0, 4, "VBA.") == 0) {
                typeName = typeName.substr(4);
            }
            // Fix 010: VB6内置对象类型 (Collection, ErrObject等) → void* (对象指针)
            static const std::unordered_set<std::string> vb6BuiltinObjTypes = {
                "Collection", "Forms", "ErrObject", "App", "Screen", "Printer", "Clipboard"
            };
            if (vb6BuiltinObjTypes.count(typeName)) {
                return "void*";
            }
            // 限定类型名 (如 Scripting.Dictionary): 用最后一部分查找符号
            std::string lookupName = typeName;
            size_t dotPos = typeName.find('.');
            if (dotPos != std::string::npos) {
                std::string shortName = typeName.substr(dotPos + 1);
                auto* dotSym = symTab_.lookupModule(shortName);
                if (dotSym) lookupName = shortName;
            }
            // Fix 164z: 项目符号查找必须**先于** typeSys_.resolveTypeName。
            // 原来 resolveTypeName 在前, 其 "vb" 前缀 ⇒ 枚举 ⇒ Long 启发式会抢先
            // 命中项目类名, 如 `Dim This As VBFlexGrid` → resolveTypeName("VBFlexGrid")
            // 首两字母 "vb" 命中 type_system.cpp 的启发式 → Long(int32_t) → 类实例
            // 被声明成 4 字节标量: VBFlexGridBase.bas 的 FlexWindowProc/FlexReaderModeScroll
            // 里 `Dim This As VBFlexGrid` + FlexObjSetAddRef(ObjPtr(Me)) 把 8 字节
            // 对象指针写进 int32_t → 截断 + 后续 AddRef 把类结构体当 COM 解引用 → 0xC0000005.
            // 检查是否是类名 → 映射为类结构体指针
            // Fix 107: 用 lookupTypeSymbol (含 $ty 回退), 否则同名过程会遮蔽类型.
            // tB Interface 契约 (ai/022 B04): 新式接口名 -> 薄指针 vb6_ivref_<I>*.
            // 必须排在 Class 符号分支之前: 头行宿主的 .cls 同时也是一个同名 Class 符号,
            // 走 legacy 分支会得到根本不存在的 vb6_iface_<I> 胖对类型.
            {
                const std::string ivType = ivrefCType(lookupName);
                if (!ivType.empty()) return ivType;
            }
            auto* clsSym = lookupTypeSymbol(lookupName);
            // 第403格: 限定名 (`Scripting.Dictionary`) 指向类型库, 不能被工程内同名类
            // `Dictionary` 抢走。否则字段被声明成 vb6_cls_Dictionary*, 而 Set 进去的是
            // 外部 COM 指针 -> 后续属性调用按工程结构体解引用 -> 0xC0000005。
            // 裸名仍走原次序 (工程类优先, 与 VB6 "工程内声明优先于引用库" 一致)。
            if (dotPos != std::string::npos) {
                const Scope* sh = symTab_.sharedScope();
                Symbol* ext = sh ? sh->peek(Symbol::toLower(typeName.substr(dotPos + 1))) : nullptr;
                if (ext && (ext->kind == SymbolKind::ComClass ||
                            ext->kind == SymbolKind::ComInterface) &&
                    clsSym && clsSym->kind == SymbolKind::Class) {
                    clsSym = ext;
                }
            }
            if (clsSym && clsSym->kind == SymbolKind::Class) {
                // P6.4: 接口类 → vb6_iface_<Name> 包装类型 (非指针)
                if (clsSym->isInterface) {
                    usedVb6IfaceTypes_.insert(cIdent(clsSym->name));  // 收集用于前向声明
                    return "vb6_iface_" + cIdent(clsSym->name);
                }
                // Fix 010: 收集类类型名用于前向声明
                usedClassTypes_.insert(cIdent(clsSym->name));
                return "vb6_cls_" + cIdent(clsSym->name) + "*";
            }
            // Fix <vbeclipse> rev7 (回归修复后回位): 工程类名表兜底 —— 只在**符号真值查不到**
            // 时才走。rev7 首版把这条短路放在 lookupTypeSymbol 之前, 出发点是"跨模块工程类
            // (View/Folder/PopupMenu/SplitBar) 在消费模块里常常查不到符号, 掉到末尾兜底
            // `return "void*"` ⇒ ByRef 变 void** 实参装箱错位 → 堆损坏" —— 那个洞是真的,
            // 但位置错了: 短路抢在 Class 分支前面, 连"符号查得到且带 isInterface 标记"
            // (driver 阶段 3.6 对 Implements 宿主逐模块打标) 的名字也一并劫走, 发成裸类指针。
            // 实测 BalloonTooltips: `Dim Subclass As ISubclass` (ISubclass 是 VB_Creatable=True
            // 的接口宿主, 进不了 ivref 表) 被劫成 `vb6_cls_ISubclass*`, 而 Set 侧仍发
            // `vb6_iface_ISubclass_wrap_<Impl>(...)` ⇒ C2440, 整个工程编不过 (GA vbp#2)。
            // 现在的次序: ivrefCType(tB 接口) → Class 符号分支(按 isInterface 真值分流:
            // 宿主发 vb6_iface_<Name> 包装 / 普通类发 vb6_cls_<Name>*) → 本兜底(只救
            // "符号真查不到"的名字, 免得掉 void*) → ComClass 分支。rev17 之后工程类符号
            // 已铺进消费模块, 兜底平时不触发; 判据仍是 projClassNames_ 纯名字表, 查不中
            // 就是真外部类型, 不会把 stdole.Font 之类拉成原生。
            {
                const std::string projCls = projectClassNameOf(typeName);
                if (!projCls.empty()) {
                    usedClassTypes_.insert(cIdent(projCls));
                    return "vb6_cls_" + cIdent(projCls) + "*";
                }
            }
            // P6.3: 检查是否是COM coclass/接口 → 映射为接口指针类型 (前期绑定)
            if (clsSym && (clsSym->kind == SymbolKind::ComClass || clsSym->kind == SymbolKind::ComInterface)) {
                // Fix <vbeclipse>-2 (原) / rev7 (现): 判据是"本工程有没有同名类模块", 不是
                // isExternal. --emit-c 的类型库**自动加载**会把 Shell32 的 coclass `Folder`
                // (默认接口 `IFolder`)、ScrRun 的 `Dictionary`/`FileSystemObject` 等注进**每一个**
                // 模块的符号表, 且这些内建符号 `isExternal == false`(只置了 isBuiltin).
                // vbeclipse 的 Folder.cls 与它同名 —— 在 ucPerspective.ctl 的模块表里
                // `lookupTypeSymbol("Folder")` 会命中**内建 ComClass**, 工程自己的 Class 符号
                // 并不在这一张表里. VB6 规则是"工程内定义优先于引用库"。
                //
                // ⚠ rev7/回归修复: 这条判据现在位于 Class 符号分支**之后** (见上) ——
                // 符号真值优先 (isInterface 宿主发 vb6_iface_ 包装, 普通工程类发 vb6_cls_),
                // 落到本分支的名字只剩"符号查不到而工程名表兜住"和 TLB 内建两类;
                // 工程类名兜底已在上一段抢走, 这里只处理 TLB 符号, 不再重复问那张表。
                // 限定名 (Scripting.Folder) 保留点号 → projectClassNameOf 查不中 → 走 COM,
                // 不会把真·外部同名 coclass 拉成原生。
                //
                // 若误判成 vb6_ComIface_IFolder* 走 COM, 生成的就是
                //   `vb6_cls_List* w = (vb6_cls_List*)(*Folder);`  (ucPerspective.c)
                // —— 把原生 vb6_cls_Folder* 当 IDispatch/List 解引用, 运行期 0xC0000005
                // (vb6_List_Item 读 NULL+0xc).
                // 生成类型化接口指针: vb6_ComIface_<InterfaceName>*
                // 运行时通过vb6_ComQI获取, vtable直接调用
                std::string ifaceName = clsSym->name;
                if (clsSym->kind == SymbolKind::ComClass && !clsSym->comDefaultIfaceName.empty()) {
                    ifaceName = clsSym->comDefaultIfaceName;
                }
                std::string cIfaceName = cIdent(ifaceName);
                usedComIfaceTypes_.insert(cIfaceName);  // 收集接口类型名用于typedef
                return "vb6_ComIface_" + cIfaceName + "*";
            }
            // 检查是否是用户定义类型 (UDT) → vb6_type_<Name>
            // Fix 107: 同 clsSym, 用类型感知查找避免同名过程遮蔽.
            auto* udtSym = lookupTypeSymbol(lookupName);
            if (udtSym && udtSym->kind == SymbolKind::UserDefinedType) {
                // UDT 符号用规范名 (TypeLib record 如 `oleexp.SIZE`/大小写差异 → `SIZE`):
                // 与 ensureRawRecordType 的 `vb6_type_<Name>` 定义同名同大小写。
                const std::string udtCanon = udtSym->name.empty() ? simple.name : udtSym->name;
                usedUdtTypes_.insert(cIdent(udtCanon));
                return "vb6_type_" + cIdent(udtCanon);
            }
            // 检查是否是枚举类型 → 基础类型int32_t (VB6枚举底层是Long)
            if (udtSym && udtSym->kind == SymbolKind::EnumType) {
                if (std::getenv("C3_DBG_TYPEREF") && typeName.find("Docking") != std::string::npos)
                    std::cerr << "[TYPEREF] enum name='" << typeName << "' -> int32_t\n";
                return "int32_t";
            }
            // Delegate 类型 (tB 扩展) → intptr_t: 委托值 = 生成调用桩的地址,
            // 与 LongPtr 位兼容 (语义层 resolveTypeRef 同口径).
            if (udtSym && udtSym->kind == SymbolKind::Delegate) {
                return "intptr_t";
            }
            // Fix 164z: 项目符号 (类/COM/UDT/枚举) 全部查空后才允许走类型系统启发式。
            // 理由见上方 Fix 164z 注释。VB./VBA. 限定的对象末段 (Control/Form 等) 在
            // type_system.cpp 最前单独处理 (返回 Object), 不受本次移位影响。
            Vb6Type t = typeSys_.resolveTypeName(typeName);
            if (t != Vb6Type::Unknown) {
                return mapType(t);
            }
            // Fix 010b: VB6标准库与外部COM库的类型映射
            // 以下类型不在项目符号表中, 但均为VB6/COM标准类型
            // 注意: 能在符号表中找到的用户类型会已在上面被处理

            // VB6语言类型别名
            // Fix 081e: LongPtr now has its own Vb6Type::LongPtr → intptr_t
            // (handled by resolveTypeName + mapType, this fallback is for edge cases)
            // 账 #228: 从这里往下全是**按名字形状/名单**的内在与外部库别名档, 问的必须是
            // 类型本名而不是"库.本名"整串 —— VB6 里 `As OLE_COLOR` 与 `As stdole.OLE_COLOR`
            // 是同一种类型的两种拼法, 库前缀只是出处。上面那几档符号分支 (ivref/Class/UDT/
            // 枚举/ComClass) 各按自己的规则处理限定名 (lookupName 那里"折裸名"要符号真查得到),
            // 能落到这里的名字已经把所有项目符号都查空了, 再拿整串去比对名单就是第二套口径:
            // 实测限定那一形以前一路掉到本函数末尾的兜底 `void*`, 而裸名答 `int32_t`
            // —— 同一枚 VBFlexGrid 事件 (`.ctl` 写 OLE_COLOR、容器写 stdole.OLE_COLOR) 于是
            // 发送侧交 4 字节、处理器收 8 字节指针, x64 上高 32 位是垃圾。
            std::string aliasName = lookupName;
            {
                const size_t dp8 = aliasName.rfind('.');
                if (dp8 != std::string::npos) aliasName = aliasName.substr(dp8 + 1);
            }

            if (aliasName == "LongPtr") {
                return "intptr_t";
            }
            if (aliasName == "LongLong") {
                return "int64_t";   // Fix 084m: 恒 64 位有符号 (与 LongPtr 的架构宽度不同)
            }
            // C3 扩展 (ai/032): 新整型兜底。正规路径是 typeSys_.resolveTypeName
            // 认出名字后返回 mapType(t), 走到这里说明符号表与类型系统都没认出来 ——
            // 与 LongLong 一样再钉一次, 免得同一种类型有两种答案。
            if (aliasName == "SByte")     return "int8_t";
            if (aliasName == "UInteger")  return "uint16_t";
            if (aliasName == "ULong")     return "uint32_t";
            if (aliasName == "ULongLong") return "uint64_t";
            // VB6内置枚举类型 (Vb前缀): VbCompareMethod, VbTriState, VbFileAttribute等
            // VB6枚举底层是Long (int32_t)
            if (aliasName.size() >= 2 && aliasName.compare(0, 2, "Vb") == 0) {
                return "int32_t";
            }
            // COM类型别名 (OLE_前缀): OLE_COLOR, OLE_HANDLE等, 通常为DWORD
            if (aliasName.size() >= 4 && aliasName.compare(0, 4, "OLE_") == 0) {
                return "int32_t";
            }
            // ADODB等外部COM库枚举类型: 名称以Enum结尾
            // 如 EventStatusEnum, ExecuteOptionEnum, CursorTypeEnum等
            if (aliasName.size() >= 4 &&
                aliasName.compare(aliasName.size() - 4, 4, "Enum") == 0) {
                return "int32_t";
            }
            // ADODB等外部COM库对象类型 → void* (COM对象指针)
            static const std::unordered_set<std::string> comObjTypes = {
                "Connection", "Recordset", "Command", "Parameter",
                "Field", "Fields", "Error", "Errors", "Property",
                "Properties", "Stream"
            };
            if (comObjTypes.count(aliasName)) {
                return "void*";
            }
            // Fix 010c: VB6标准枚举类型别名 (不带Vb前缀的常用枚举)
            // 这些类型在VB6中等价于对应的Vb*枚举, 底层都是Long
            static const std::unordered_set<std::string> vb6EnumAliases = {
                "CompareMethod", "TriState", "FirstDayOfWeek", "FirstWeekOfYear",
                "MsgBoxResult", "MsgBoxStyle", "FileAttribute", "DateFormat",
                "Calendar", "DateTimeFormat", "CallType", "VariantType",
                "VarType", "QueryDef", "EditModeEnum", "FieldAttributeEnum"
            };
            if (vb6EnumAliases.count(aliasName)) {
                return "int32_t";
            }
            // 兜底: 未知类型 (如窗体模块名、外部COM类型别名等) → void*
            // Fix 010c: 窗体模块(.frm)未注册为Class符号, 但VB6中可作为类型使用
            // 任何不是内置类型/UDT/枚举/类/COM类型的名称都视为通用对象指针
            if (std::getenv("C3_DBG_TYPEREF"))
                std::cerr << "[TYPEREF] unresolved name='" << typeName << "' lookup='" << lookupName << "'\n";
            return "void*";
        }
        case ASTNodeKind::ArrayTypeRef:
            return "vb6_SafeArray1D*";  // SAFEARRAY指针
        case ASTNodeKind::FixedStringTypeRef:
            return "BSTR";
        default:
            return "vb6_VARIANT";
    }
}

// Fix 081e: Declare函数返回类型映射
// 在VB6 Declare语句中, 返回值Long常用于返回句柄/指针(HDC/HBITMAP/HWND等)。
// x64下int32_t只有4字节,无法容纳8字节指针,导致截断和后续崩溃。
// LongPtr已经通过mapType映射为intptr_t, 这里只需将Long返回值也映射为intptr_t。
// 映射为intptr_t: x86下4字节(兼容), x64下8字节(与指针同大小)。
std::string CCodeGen::mapDeclareType(ASTNode* typeRef) {
    if (!typeRef) return "vb6_VARIANT";
    std::string base = mapTypeRef(typeRef);
    if (base == "int32_t") {
        // 检查是否是Long类型 (LongPtr已通过mapType返回intptr_t)
        if (typeRef->kind == ASTNodeKind::SimpleTypeRef) {
            auto& simple = static_cast<SimpleTypeRef&>(*typeRef);
            if (simple.name == "Long") {
                return "intptr_t";
            }
        }
    }
    return base;
}

// Fix 010b: 常量折叠 — 将VB6 AST表达式求值为int64_t编译期常量
// 用于enum成员值 (如 2^0 → 1, 2^1|2^2 → 6, &H10 → 16)
bool CCodeGen::tryEvalConstInt(ASTNode* expr, int64_t& result) {
    if (!expr) return false;

    switch (expr->kind) {
    case ASTNodeKind::LiteralExpr: {
        auto* lit = static_cast<LiteralExpr*>(expr);
        switch (lit->literalKind) {
        case LiteralKind::Integer:
            result = lit->intValue;
            return true;
        case LiteralKind::Long:
            result = lit->longValue;
            return true;
        case LiteralKind::LongPtr:  // Fix 082: ^ 后缀 (VBA7)
            result = lit->longValue;
            return true;
        case LiteralKind::Boolean:
            result = lit->boolValue ? 1 : 0;
            return true;
        case LiteralKind::Double:
        case LiteralKind::Single:
            // Integer-only folding must not truncate floating operands.
            // E.g. PI / 2 must remain a floating expression, not 3 / 2 == 1.
            return false;
        default:
            return false;
        }
    }
    case ASTNodeKind::UnaryExpr: {
        auto* unary = static_cast<UnaryExpr*>(expr);
        int64_t val;
        if (!tryEvalConstInt(unary->operand.get(), val)) return false;
        switch (unary->op) {
        case UnaryOp::Negate:
            result = -val;
            return true;
        case UnaryOp::Not:
            result = ~val;
            return true;
        }
        return false;
    }
    case ASTNodeKind::BinaryExpr: {
        auto* bin = static_cast<BinaryExpr*>(expr);
        int64_t l, r;
        if (!tryEvalConstInt(bin->left.get(), l)) return false;
        if (!tryEvalConstInt(bin->right.get(), r)) return false;
        switch (bin->op) {
        case BinaryOp::Add: result = l + r; return true;
        case BinaryOp::Sub: result = l - r; return true;
        case BinaryOp::Mul: result = l * r; return true;
        case BinaryOp::Div:
            // VB6 '/' is floating division even when both operands are integers.
            return false;
        case BinaryOp::IntDiv:
            if (r == 0) return false;
            result = l / r; return true;
        case BinaryOp::Mod:
            if (r == 0) return false;
            result = l % r; return true;
        case BinaryOp::Pow: {
            // 整数幂运算
            if (r < 0) return false;
            int64_t base = l, exp = r;
            int64_t pw = 1;
            while (exp > 0) {
                if (exp & 1) pw *= base;
                base *= base;
                exp >>= 1;
            }
            result = pw;
            return true;
        }
        case BinaryOp::Or:  result = l | r; return true;
        case BinaryOp::And: result = l & r; return true;
        case BinaryOp::Xor: result = l ^ r; return true;
        case BinaryOp::Eqv: result = ~(l ^ r); return true;
        case BinaryOp::Imp: result = (~l) | r; return true;
        default:
            return false;  // 比较、连接等不适用于enum常量
        }
    }
    case ASTNodeKind::MemberAccessExpr: {
        // 账 #b824 (BSNOWCALC 1088): VB6 限定枚举成员访问 `EnumType.Member` 是编译期整型常量。
        //   语义层 (visit EnumDecl) 把每个成员按**裸名**登记为 EnumMember + constIntValue,
        //   emitExpr 也据此发出整数 (如 `#define m_def_Style (1)`), 但本折叠器此前无
        //   MemberAccessExpr 分支 → 落 default:false → 无 As 的 `Const X = EnumType.M` 在
        //   cgen_decl.cpp 被误登 knownVariantVars_ → 数值目标赋值包 vb6_VariantToLong(<int 宏>)
        //   → C2440。补这一支使后端折叠与 emitExpr/语义层同口径。判据极窄: object 解析为
        //   EnumType 且 memberName 解析为带 const 值的 EnumMember 才折, 不碰 arr.Field/obj.Prop。
        auto* ma = static_cast<MemberAccessExpr*>(expr);
        if (ma->object && ma->object->kind == ASTNodeKind::IdentifierExpr) {
            auto* owner = static_cast<IdentifierExpr*>(ma->object.get());
            const Symbol* enumTy = symTab_.lookup(owner->name);
            if (enumTy && enumTy->kind == SymbolKind::EnumType) {
                const Symbol* em = symTab_.lookup(ma->memberName);
                if (em && em->kind == SymbolKind::EnumMember && em->hasConstValue) {
                    result = em->constIntValue;
                    return true;
                }
            }
        }
        return false;
    }
    case ASTNodeKind::IndexOrCallExpr: {
        // 处理 vb6_Pow(base, exp) 调用
        auto* call = static_cast<IndexOrCallExpr*>(expr);
        if (!call->callee) return false;
        // 提取被调用者名称
        std::string fnName;
        if (auto* id = dynamic_cast<IdentifierExpr*>(call->callee.get())) {
            fnName = id->name;
        } else {
            return false;
        }
        // 转小写比较
        std::string fnLower = fnName;
        for (auto& c : fnLower) c = (char)tolower(c);
        if (fnLower == "pow" && call->positional.size() == 2) {
            int64_t base, exp;
            if (!tryEvalConstInt(call->positional[0].get(), base)) return false;
            if (!tryEvalConstInt(call->positional[1].get(), exp)) return false;
            if (exp < 0) return false;
            int64_t pw = 1;
            while (exp > 0) {
                if (exp & 1) pw *= base;
                base *= base;
                exp >>= 1;
            }
            result = pw;
            return true;
        }
        return false;
    }
    case ASTNodeKind::IdentifierExpr: {
        auto* id = static_cast<IdentifierExpr*>(expr);
        // 同枚举兄弟成员优先 (VbEclipse 批次): `MSG_BOTH = MSG_AFTER Or MSG_BEFORE` 里
        // 的裸兄弟名在 cgen 这一层用 symTab_ 查不到 (见 cgen_state.inc 注释), 不先查这张
        // 表就会走回退路径吐出裸标识符 → C2065/C2057。
        if (!enumSiblingConsts_.empty()) {
            // 走 cIdent: 引用侧也可能带方括号转义 (`[MSG_AFTER]`), 与建表侧同形才查得到
            std::string low = cIdent(id->name);
            for (auto& c : low) c = (char)tolower(c);
            auto sib = enumSiblingConsts_.find(low);
            if (sib != enumSiblingConsts_.end()) {
                result = sib->second;
                return true;
            }
        }
        // Fix 010c: 查找符号表中的常量 (跨模块Public Const)
        auto* sym = symTab_.lookup(id->name);
        if (sym && sym->kind == SymbolKind::Constant && sym->hasConstValue) {
            result = sym->constIntValue;
            return true;
        }
        // 也检查枚举成员
        if (sym && sym->kind == SymbolKind::EnumMember) {
            result = sym->constIntValue;
            return true;
        }
        // §11.286: 工程内**已折叠过**的整型 Const —— 符号表对私有模块级 Const 不一定
        // 带 hasConstValue，但发码这一层在 cgen_decl.cpp 里为可折叠的 Const 存了一份
        // moduleIntConstValues_。cTaskDialog 的 `Private Const DTN_DATETIMECHANGE =
        // (DTN_FIRST + 1)` 就靠这一格：DTN_FIRST 是兄弟 Const（`(H_MAX - 760&)`），
        // 两条路都查不到它 ⇒ 回退整式发码 ⇒ `vb6_VarAddV(...)` 把 Long 常量发成
        // VARIANT 结构 ⇒ 使用处的 `Select Case NM.code` 比结构 (C2088/C2440)。
        {
            std::string low = id->name;
            for (auto& c : low) c = (char)tolower(c);
            auto itMod = moduleIntConstValues_.find(low);
            if (itMod != moduleIntConstValues_.end()) {
                result = itMod->second;
                return true;
            }
        }
        return false;
    }
    default:
        return false;
    }
}

} // namespace vb6c3
