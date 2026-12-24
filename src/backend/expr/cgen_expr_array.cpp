#include "backend/cgen.hpp"
#include <algorithm>
#include <cctype>
#include <iostream>
#include <functional>
#include <cstdio>

namespace vb6c3 {

// --- cgen_expr_array.cpp: SafeArray / 数组元素类型辅助方法 ---

std::string CCodeGen::mapSaElemType(Vb6Type type) const {
    switch (type) {
        case Vb6Type::Boolean:  return "vb6_sa_bool";
        case Vb6Type::Byte:     return "vb6_sa_byte";
        case Vb6Type::Integer:  return "vb6_sa_int";
        case Vb6Type::Long:     return "vb6_sa_long";
        case Vb6Type::Single:   return "vb6_sa_single";
        case Vb6Type::Double:   return "vb6_sa_double";
        case Vb6Type::Date:     return "vb6_sa_date";   // 账 §11.181: 以前并到 vb6_sa_double, 标签就丢了
        case Vb6Type::Currency: return "vb6_sa_currency";  // P1-9修复: 8-byte Currency
        case Vb6Type::String:   return "vb6_sa_bstr";
        case Vb6Type::Variant:  return "vb6_sa_variant";
        case Vb6Type::Object:   return "vb6_sa_ptr";
        // Fix 191: LongPtr/LongLong 是指针宽度整数, 不能落到 default 的 Variant 载体。
        // VTableHandle.bas 的手写 vtable 子类化要求 `VTableIPAO(0 To 9) As LongPtr`
        // 是紧密排布的 8 字节槽 —— 它把 VarPtr(VTableIPAO(0)) 直接当 COM vtable 用。
        // 按 Variant 分配后步长变 16 字节、槽内容是 vb6_VARIANT 头部, 伪 vtable 的
        // 第 5 槽读出 3 (VT_I4), 于是 (3 + 0x28) 读 → 0xC0000005 (左键点网格即崩)。
        case Vb6Type::LongPtr:  return "vb6_sa_ptr";
        default:                return "vb6_sa_variant";
    }
}

std::string CCodeGen::mapSaElemCType(Vb6Type type) const {
    switch (type) {
        case Vb6Type::Boolean:  return "int16_t";
        case Vb6Type::Byte:     return "uint8_t";
        case Vb6Type::Integer:  return "int16_t";
        case Vb6Type::Long:     return "int32_t";
        case Vb6Type::Single:   return "float";
        case Vb6Type::Double:   return "double";
        case Vb6Type::Date:     return "double";
        case Vb6Type::String:   return "BSTR";
        case Vb6Type::Variant:  return "vb6_VARIANT";
        // 账 #305 §11.164 (第一百八十一刀): Currency 元素槽改 double —— 与标量同一口径。
        // 旧值是 int64_t (按 VT_CY 的放大整数布局猜的)，但赋值站只发 vb6_CCur(...)
        // 不乘 10000 ⇒ 小数直接被截 (真机 P186 vs C3 旧版: A1 10.1235 vs 10)。
        // 改成 double 后: 写入走 vb6_CCur 圈到 4 位, 读出就是同一个值, ByRef 传元素
        // 也能真接上 (double*); 与 COM 的 VT_CY 布局差异列在册。
        case Vb6Type::Currency: return "double";
        case Vb6Type::Object:   return "void*";
        case Vb6Type::LongPtr:  return "intptr_t";  // Fix 191: 见 mapSaElemType 同处注释
        default:                return "vb6_VARIANT";
    }
}

Vb6Type CCodeGen::resolveArrayElemType(ASTNode* typeRef) const {
    if (!typeRef) return Vb6Type::Variant;
    if (typeRef->kind == ASTNodeKind::ArrayTypeRef) {
        auto& arrType = static_cast<ArrayTypeRef&>(*typeRef);
        return resolveArrayElemType(arrType.elementType.get());
    }
    // §11.232 (第二百五十刀): 定长串数组 (`Dim a(1 To 2) As String * 5`) 的元素是**串**。
    // 旧行为落到最底下的 Variant ⇒ 元素成为 Variant 槽: `a(1) = "abcdefgh"` 原样存 8 个字符
    // (真机 P362 B10 = `abcde`), `a(1) = "ab"` 不补空格 (B11 = `ab   `), 而且 2 维那一形
    // 的 `Len(b(1,2))` 直接 C2440 (`vb6_Len(vb6_VARIANT)`)。
    // 元素档改成 String 后, 存储是 BSTR 槽 (与模块级 `Private g As String * N` 同模型),
    // 赋值站按元素宽度 N 收口 (fixedStrLenOfExpr 新增的那个分支持这一形)。
    if (typeRef->kind == ASTNodeKind::FixedStringTypeRef) return Vb6Type::String;
    if (typeRef->kind == ASTNodeKind::SimpleTypeRef) {
        auto& simple = static_cast<SimpleTypeRef&>(*typeRef);
        // b858: 类型库限定枚举类型 (`As WinSubHook.eMsg`) 的数组元素。
        //  driver 按裸名登记 typelib TKIND_ENUM 为 EnumType(Long)，但 resolveArrayElemType
        //  原先只拿整串 "WinSubHook.eMsg" 查符号 → miss → 回落 Variant/Object ⇒
        //  `aMsgTbl() As WinSubHook.eMsg` 被发成 vb6_sa_ptr（Object 数组），元素里存的是
        //  消息号整数，读出时 vb6_ObjectScalarDouble 把它当活对象 → 运行期 450。
        //  窄门控：点号前缀 ∈ knownTypelibLibNames_ 且裸名在类型符号表里是 EnumType → Long。
        {
            const size_t dot858 = simple.name.rfind('.');
            if (dot858 != std::string::npos && !knownTypelibLibNames_.empty()) {
                std::string lib858 = simple.name.substr(0, dot858);
                std::transform(lib858.begin(), lib858.end(), lib858.begin(), ::tolower);
                if (knownTypelibLibNames_.count(lib858)) {
                    if (auto* enum858 = lookupTypeSymbol(simple.name.substr(dot858 + 1))) {
                        if (enum858->kind == SymbolKind::EnumType) return Vb6Type::Long;
                    }
                }
            }
        }
        Vb6Type t = typeSys_.resolveTypeName(simple.name);
        if (t != Vb6Type::Unknown) return t;
        // Fix 090by: VB6 内置对象类型 (VBA 标准对象, 无 typelib 符号) —
        // Collection/Forms/ErrObject/App/Screen/Printer/Clipboard.
        // 与 semantic_analyzer.cpp vb6BuiltinObjTypes 一致, 处理为 Object.
        // 若不识别, resolveTypeName/lookup 均 miss → 回落 Variant → 类字段
        // (Private x As Collection) 被误注册 classVariantMembers_ → 类内
        // m_Col(i) 生成 vb6_VariantArrayGet(&me->m_Col, i) (C2172 实参不是
        // 指针), 而非 void* COM 字段的 vb6_ComCall(me->m_Col, L"Item", ...).
        {
            std::string nm0 = simple.name;
            std::string nmLower0;
            nmLower0.resize(nm0.size());
            std::transform(nm0.begin(), nm0.end(), nmLower0.begin(), ::tolower);
            if (nmLower0.size() > 4 && nmLower0.compare(0, 4, "vba.") == 0) {
                nmLower0 = nmLower0.substr(4);
            }
            static const std::unordered_set<std::string> vb6BuiltinObjTypes = {
                "collection", "forms", "errobject", "app", "screen", "printer", "clipboard",
                "control", "form", "console"  // Fix 161: Console (twinBASIC 口径)
            };
            if (vb6BuiltinObjTypes.count(nmLower0)) return Vb6Type::Object;
        }
        // Fix 049b: 项目内 UDT/Enum/类名 需查符号表 (typeSys_ 只含内置类型)。
        // 否则 Dim x() As 某UDT (且该 UDT 声明位于 Dim 之后, Fix 049 预扫描已注册)
        // 的元素类型退回 Variant → arrayElemTypes_ 记录 Variant → 元素访问生成
        // VB6_SA_AT(vb6_VARIANT, ...).字段 (C2039/C2223) → With 对象类型也变 Variant,
        // 成员解析退化为跨模块类查找 (如 .Pos 误解析到 cToast.Pos, C2198)。
        // 与 resolveArrayUdtElemCType (Fix 055b) 的符号表回退保持一致。
        // Fix 107: 用 lookupTypeSymbol — 类型与过程同名时 (Fix 103 把类型存到
        // <name>$ty), 通用 lookup 命中过程符号 → 枚举/UDT 字段回落 Variant,
        // 与 mapTypeRef 的 int32_t/vb6_type_x 不一致 → C2440.
        if (auto* sym = lookupTypeSymbol(simple.name)) {
            if (sym->kind == SymbolKind::UserDefinedType) return Vb6Type::UserDefinedType;
            if (sym->kind == SymbolKind::EnumType) return Vb6Type::Long;
            if (sym->kind == SymbolKind::Class || sym->kind == SymbolKind::ComClass ||
                sym->kind == SymbolKind::ComInterface || sym->kind == SymbolKind::ComModule ||
                sym->kind == SymbolKind::ComGlobalNs) {
                return Vb6Type::Object;
            }
        }
        // Fix 097: 无 vb 前缀的 VBA 枚举别名 — CompareMethod 是 Long
        // (与 type_system.cpp resolveTypeName 的 Fix 097 对齐, 否则字段声明
        // 映射 int32_t 而此处回落 Variant, 类工厂初始化生成
        // me->m_CompareMode = vb6_VariantEmpty() → C2440, Dictionary.cls:45).
        {
            std::string nm097 = simple.name;
            std::transform(nm097.begin(), nm097.end(), nm097.begin(), ::tolower);
            if (nm097 == "comparemethod") return Vb6Type::Long;
        }
        return Vb6Type::Variant;
    }
    return Vb6Type::Variant;
}

// 账 #476 §B190 (第一百九十刀的第一步: 收出口) —— 「这个成员的声明档」的唯一答案。
// 两腿, 都由**调用方**把 owner 解好再传进来:
//   ① UDT 所有者 (ownerUdtCType = `vb6_type_X`) → 问 udtMembers (§B220 那枚的老来源,
//      原样搬进来, 不留第二份答案)。
//   ② 工程类所有者 (ownerClassName = 类名) → 问 clsreg_ 里那个模块的 structFieldDecls
//      (含继承字段, 根→叶)。类字段那一腿**以前没有答案** —— 这就是 §B190 那 11 处 C2064 的根。
// 只有**动态**数组成员答 ok=true; 定长数组 (arraySize>0) 与标量字段答 false, 调用点照旧
// 走它们自己那条路 (Pattern A / 普通字段), 不许被本格接走。
bool CCodeGen::resolveMemberArrayDecl(const std::string& ownerUdtCType,
                                     const std::string& ownerClassName,
                                     const std::string& memberName,
                                     MemberArrayDecl& out) const {
    out = MemberArrayDecl();
    if (memberName.empty()) return false;
    const std::string mem = Symbol::toLower(memberName);
    const std::string memM = "m_" + mem;   // 字段名两种拼法都在 (与 classFieldKind 同口径)

    auto fillFromUdtMember = [&](const struct Symbol::UdtMemberInfo& mi) {
        out.ok = true;
        out.isDynamic = true;
        out.elemType = mi.type;
        // §56.71: UDT 里的 `As <项目类>` 成员在语义层常落成 Variant + typeRefName
        // (ai/022 B08f-1 D37: 跨模块 Class 符号 stage 3.5 才注入本模块作用域)。
        // 而分配侧 (`ReDim .items(0) As ClsX`) 走 resolveArrayElemType，拿到
        // `As <类>` 的 AST 时早已答 Object ⇒ 分配出的是 vb6_sa_ptr 指针数组。
        // 这里若仍按 Variant 发 `VB6_SA_AT(vb6_VARIANT, …)` / vb6_VariantAssign，
        // 就是拿 4 字节槽当 16 字节 Variant 写 (堆越界)，而且元素读永远绕过类
        // (VariantToObject) ⇒ 接收者落 vb6_ComCall 晚绑定，Friend 成员直接 438。
        // 实测 PhotoDemon pdSpriteSheet.cls:238 `.imgSpriteSheets(0).CreateFromExistingDIB`。
        // 名字查得到工程 Class 时按 Object 一档 (与 ReDim 侧 / 普通类数组一致)。
        if (out.elemType == Vb6Type::Variant && !mi.typeRefName.empty()) {
            std::string tn = mi.typeRefName;
            if (tn.size() > 4 && tn.compare(0, 4, "VBA.") == 0) tn = tn.substr(4);
            Symbol* refSym = symTab_.lookupModule(tn);
            if (refSym && refSym->kind == SymbolKind::Class) {
                out.elemType = Vb6Type::Object;
            }
        }
        out.isUdt = (out.elemType == Vb6Type::UserDefinedType);
        // Fix 092s: UDT 元素必须发 vb6_type_<UDT>; mapSaElemCType 对 UserDefinedType 会
        // 退化成 vb6_VARIANT ⇒ 元素大小/取址全错 (cTlsSocket 4086/4093 实测)。
        out.elemCType = (out.isUdt && !mi.typeRefName.empty())
            ? ("vb6_type_" + cIdent(mi.typeRefName)) : mapSaElemCType(out.elemType);
        out.arrayRank = mi.arrayRank;
    };

    // ---- 腿①: UDT ----
    if (!ownerUdtCType.empty()) {
        const std::string prefix = "vb6_type_";
        if (ownerUdtCType.size() <= prefix.size()
            || ownerUdtCType.compare(0, prefix.size(), prefix) != 0) return false;
        Symbol* udtSym = symTab_.lookupModule(ownerUdtCType.substr(prefix.size()));
        if (!udtSym) udtSym = symTab_.lookup(ownerUdtCType.substr(prefix.size()));
        if (!udtSym || udtSym->kind != SymbolKind::UserDefinedType) return false;
        for (auto& mi : udtSym->udtMembers) {
            const std::string miLower = Symbol::toLower(mi.name);
            if (miLower != mem && miLower != memM) continue;
            if (!mi.isArrayDynamic) return false;      // 定长/标量: 不归本格
            fillFromUdtMember(mi);
            return true;
        }
        return false;
    }

    // ---- 腿②: 工程类 (或窗体模块) ----
    // ⚠ 这里**不能**问 clsreg_: runClassChainPrepass 在工程里没有 Inherits / 虚修饰符 /
    // Protected 成员时根本不建表 (早退), 而语料里绝大多数类正是独立的 ⇒ 查不到。
    // 正确答案来自 driver 同一次扫描运来的语法表 (classMemberArrayMap_): 它只运
    // `As <T>` 的 AST + 秩, 档位到 C 元素类型的映射就在本函数里做 —— 与发射类结构体字段
    // (cgen_base_generate_c_open.inc) 用的是**同一枚** resolveArrayElemType /
    // resolveArrayUdtElemCType, 所以分配侧与访问侧必然同档。
    if (!ownerClassName.empty() && classMemberArrayMap_) {
        auto it = classMemberArrayMap_->find(Symbol::toLower(ownerClassName));
        if (it != classMemberArrayMap_->end()) {
            const std::string mem2 = mem;
            auto f = it->second.find(mem2);
            if (f == it->second.end()) f = it->second.find(memM);
            if (f != it->second.end()) {
                const MemberArraySyntax& syn = f->second;
                // 经 const 引用读出来是 `ASTNode* const`, 而 resolveArrayElemType 吃非 const
                // 指针 ⇒ 拷一份 (内容同一个节点, 不是第二份真相)。
                ASTNode* asType = syn.asType;
                out.ok = true;
                out.isDynamic = true;
                out.elemType = asType ? resolveArrayElemType(asType) : Vb6Type::Variant;
                const std::string udtElem = asType
                    ? resolveArrayUdtElemCType(asType) : std::string();
                if (!udtElem.empty()) { out.isUdt = true; out.elemCType = udtElem; }
                else out.elemCType = mapSaElemCType(out.elemType);
                out.arrayRank = syn.rank;
                return true;
            }
        }
    }
    return false;
}

// 账 #305 §B154 (第四十二刀): ReDim 的元素档只有一个答案来源 —— 声明。
// 旧写法问的是 `resolveArrayElemType(node.asType.get())`, 而 ReDim 不带 As 子句时
// asType 为空, 于是**标量/字符串/对象**那一族一律回落 vb6_sa_variant, 只有 UDT 有回退
// (:109 查 arrayUdtElemTypes_)。可这张描述符的**访问侧**问的是另一张表 (arrayElemTypes_,
// 由六条声明路填、VB6_SA_AT / VB6_SA_ND_AT2 吃的就是它), 固定数组那条路也按声明给档
// (`Dim f(5) As String` 发 vb6_SafeArrayCreate1D(vb6_sa_bstr,…), 实测)。⇒ 同一个决定
// 两处问、动态那条漏问, 后果是造出来 24 字节一步而写进去 8 字节一步: 直接读写自己一致
// (所以看起来是好的), 而凡按描述符自己的档办事的消费方 (Destroy / Erase / 装箱元素读 /
// ArrayAssign) 全走错步长 —— 实测 `Dim a() As String` + `ReDim a(1 To 3,1 To 4)` +
// `a(2,3)="X"` 之后 `v = a` 再读 v(2,3) 交**空串**, VarType 交 8204 而不是声明那一档。
// 收成一处 = 这一枚出口: As 子句在场时**仍然优先** (VB6 语义, 且语料实测 declared==As
// 占 1580/1588, 两处相异的形状今天没有实物), 缺席时问声明表, 表里没有才回落 Variant
// (隐式 Variant 数组 / With 成员 —— 沿用 Fix 180 的「不去猜」纪律)。
// 账 #475 §B220 (第一百七十九刀): UDT 成员的动态数组 (`ReDim t.Items(1 To 3)`) 不在
// arrayElemTypes_ 里 (那张表只按裸变量名登记), 于是分配侧回落 vb6_sa_variant 而访问侧
// Pattern B 按成员声明发 VB6_SA_AT(int32_t, t.Items, i) —— 16 字节一步 vs 4 字节一步。
// owner 能由 knownUdtVars_ 认出来时, 就问**同一份** udtMembers 的 mi.type (与 Pattern B
// 同源); 认不出 (类字段 me->Foo.Items / With 成员 / 跨模块表为空) 仍回落 Variant,
// 与 Fix 180 的 resolveUdtMemberArrayCType 保持同一条边界。
// 账 #476 §B190: 点号链那一支改问**那一枚出口** (§B220 起它自己不再摸 udtMembers),
// 并且**新接上类字段**—— owner 在 knownClassVars_ 里就是工程类, 以前这一腿没有答案,
// 于是 `ReDim o.Items(1 To 3)` 分配侧回落 vb6_sa_variant 而访问侧按声明发 int32_t
// (§B220 记的就是这个病, 只是它只修了 UDT 那一半)。
// As 子句与裸变量表那两条腿不动: 前者是 VB6 语义 (写了 As 就以它为准), 后者是
// 六条声明路填的按名表 (本格管的是"成员", 不是裸变量)。
// 账 #613 (第351刀): 「With 块里那枚动态数组成员的声明档」—— owner 解析收成一枚出口。
// 顺序照访问侧 (cgen_expr_call_callee_withm.inc) 实测过的那条:
//   ① UDT owner: With 临时量在 Fix 110c 那条被登记进 knownUdtVars_ (键 = 小写临时量名)
//   ② 工程类 owner: info.className (ClassInstance 时有) → 否则 knownClassVars_[临时量]
// 两边都落到**同一枚出口** resolveMemberArrayDecl ⇒ 分配侧与访问侧同档。
bool CCodeGen::resolveWithMemberArrayDecl(const std::string& memberName,
                                           WithMemberOwner& out) const {
    out = WithMemberOwner();
    if (memberName.empty()) return false;
    if (withObjectVars_.empty() || withObjectInfoStack_.empty()) return false;
    const std::string tempVar = withObjectVars_.back();
    const std::string tempLower = Symbol::toLower(tempVar);
    auto itu = knownUdtVars_.find(tempLower);
    if (itu != knownUdtVars_.end() && itu->second.rfind("vb6_type_", 0) == 0) {
        MemberArrayDecl mad;
        if (resolveMemberArrayDecl(itu->second, std::string(), memberName, mad) && mad.ok) {
            out.ok = true;
            out.ownerIsUdt = true;
            out.ownerCType = itu->second;
            out.decl = mad;
            return true;
        }
    }
    std::string cls = withObjectInfoStack_.back().className;
    if (cls.empty()) {
        auto itc = knownClassVars_.find(tempLower);
        if (itc != knownClassVars_.end()) cls = itc->second;
    }
    if (!cls.empty()) {
        MemberArrayDecl mad;
        if (resolveMemberArrayDecl(std::string(), cls, memberName, mad) && mad.ok) {
            out.ok = true;
            out.ownerIsUdt = false;
            out.ownerCType = cls;
            out.decl = mad;
            return true;
        }
    }
    return false;
}

// 账 #613 (第351刀): 「点号链目标那枚成员的声明档」—— 分配侧与访问侧共用的那一问。
// 三种 owner: ① With 成员 (键以 '.' 开头) ② 工程类实例 (o.member) ③ UDT 变量 (t.member)。
// 顺序: With → UDT → 类 (与访问侧 cgen_expr_call_callee_withm.inc / member 站实测过的口径一致)。
bool CCodeGen::resolveDottedMemberDecl(const std::string& lowerVar,
                                        DottedMemberInfo& out) const {
    out = DottedMemberInfo();
    if (lowerVar.empty()) return false;
    if (lowerVar[0] == '.') {
        if (lowerVar.size() < 2) return false;
        WithMemberOwner wmo;
        if (!resolveWithMemberArrayDecl(lowerVar.substr(1), wmo)) return false;
        out.ok = true;
        out.ownerIsUdt = wmo.ownerIsUdt;
        out.ownerCType = wmo.ownerCType;
        out.decl = wmo.decl;
        return true;
    }
    const size_t dot = lowerVar.rfind('.');
    if (dot == std::string::npos || dot == 0 || dot + 1 >= lowerVar.size()) return false;
    const std::string owner = lowerVar.substr(0, dot);
    const std::string member = lowerVar.substr(dot + 1);
    auto itu = knownUdtVars_.find(owner);
    if (itu != knownUdtVars_.end()) {
        MemberArrayDecl mad;
        if (resolveMemberArrayDecl(itu->second, std::string(), member, mad) && mad.ok) {
            out.ok = true;
            out.ownerIsUdt = true;
            out.ownerCType = itu->second;
            out.decl = mad;
            return true;
        }
    }
    auto itc = knownClassVars_.find(owner);
    if (itc != knownClassVars_.end()) {
        MemberArrayDecl mad;
        if (resolveMemberArrayDecl(std::string(), itc->second, member, mad) && mad.ok) {
            out.ok = true;
            out.ownerIsUdt = false;
            out.ownerCType = itc->second;
            out.decl = mad;
            return true;
        }
    }
    return false;
}

Vb6Type CCodeGen::resolveReDimElemType(const std::string& lowerVar, ASTNode* typeRef) {
    if (typeRef) return resolveArrayElemType(typeRef);
    if (!lowerVar.empty()) {
        auto it = arrayElemTypes_.find(lowerVar);
        if (it != arrayElemTypes_.end()) return it->second;
        // 账 #613 (第351刀): 点号链 (With 成员 / 类实例 owner / UDT owner) 统一问**那一枚出口** ——
        // 分配侧与访问侧从此同档 (§B190 的口径: 三处同问同一个出口)。
        // With 成员的键以 '.' 开头 ⇒ 底下那条「按最后一个 . 切 owner/member」的腿要求 dot > 0,
        // 以前整条不 firing ⇒ 元素档回落 Variant ⇒ 分配按 16/24 字节一步、访问按声明档走
        // (UDT/类实例元素 ⇒ 越界写)。
        DottedMemberInfo dmi;
        if (resolveDottedMemberDecl(lowerVar, dmi)) return dmi.decl.elemType;
    }
    return Vb6Type::Variant;
}

std::string CCodeGen::resolveArrayUdtElemCType(ASTNode* typeRef) const {
    if (!typeRef) return "";
    if (typeRef->kind == ASTNodeKind::ArrayTypeRef) {
        auto& arrType = static_cast<ArrayTypeRef&>(*typeRef);
        return resolveArrayUdtElemCType(arrType.elementType.get());
    }
    if (typeRef->kind == ASTNodeKind::SimpleTypeRef) {
        auto& simple = static_cast<SimpleTypeRef&>(*typeRef);
        // 检查类型系统
        Vb6Type vtype = typeSys_.resolveTypeName(simple.name);
        if (vtype == Vb6Type::UserDefinedType) {
            return "vb6_type_" + cIdent(simple.name);
        }
        // Fix 055b: resolveTypeName 对项目内 UDT 返回 Unknown,
        // 需要在符号表中查找是否为 UserDefinedType 符号
        auto* sym = symTab_.lookup(simple.name);
        if (sym && (sym->type == Vb6Type::UserDefinedType || sym->kind == SymbolKind::UserDefinedType)) {
            return "vb6_type_" + cIdent(sym->name.empty() ? simple.name : sym->name);
        }
        sym = symTab_.lookupModule(simple.name);
        if (sym && (sym->type == Vb6Type::UserDefinedType || sym->kind == SymbolKind::UserDefinedType)) {
            return "vb6_type_" + cIdent(sym->name.empty() ? simple.name : sym->name);
        }
    }
    return "";
}

// Fix 192: 数组元素为**项目类**时返回该类名 (否则空串)。
// 与 resolveArrayUdtElemCType 对称: 后者只认 UDT, 而 `As ShapeAct` 这类元素类型
// 在 resolveArrayElemType 里被压成 Vb6Type::Object, 类名就此丢失 —— arr(i).Move
// 的接收者推断不出类, 落到通用成员访问 → VB6_SA_AT(void*, arr, i).Move(...) →
// MSVC `C2224: ".Move" 的左侧必须具有结构/联合类型` (void* 不是结构体)。
// 只认**项目内 Class** (和 COM 类): 内置对象 (Collection/Forms 等) 走 COM 晚绑定,
// 不需要也不该进这张表 (它们没有 vb6_<Cls>_<Method> 早绑定符号)。
std::string CCodeGen::resolveArrayClassElemType(ASTNode* typeRef) const {
    if (!typeRef) return "";
    if (typeRef->kind == ASTNodeKind::ArrayTypeRef) {
        auto& arrType = static_cast<ArrayTypeRef&>(*typeRef);
        return resolveArrayClassElemType(arrType.elementType.get());
    }
    if (typeRef->kind != ASTNodeKind::SimpleTypeRef) return "";
    auto& simple = static_cast<const SimpleTypeRef&>(*typeRef);
    if (simple.name.empty()) return "";
    // Fix 107 的教训: 类型与过程可能同名, 必须用 lookupTypeSymbol (查 <name>$ty)
    // 而不是通用 lookup, 否则命中的是过程符号。
    const Symbol* sym = lookupTypeSymbol(simple.name);
    if (!sym) return "";
    // 只认**项目内 Class**。ComClass (typelib 导入的外部 COM 类) 的成员访问走
    // vb6_ComCall 晚绑定, 把它登记进来会让 inferClassTypeOfExpr 返回类名、把调用
    // 引向并不存在的 vb6_<Cls>_<Method> 早绑定符号 —— 按"宁少列不可多列"排除。
    if (sym->kind == SymbolKind::Class) return simple.name;
    return "";
}

// 数组元素是类型库 COM 类型 (ComClass / ComInterface) 时返回该符号，否则 nullptr。
// 与 resolveArrayClassElemType 对称：纯接口 (如 VBDX9.TLB 的 D3DXFont) 没有 coclass，
// 同样只能从声明获取元素类型，`arr(i).Method` 才能按 raw vtable 早绑定发码。
const Symbol* CCodeGen::resolveArrayComElemType(ASTNode* typeRef) const {
    if (!typeRef) return nullptr;
    if (typeRef->kind == ASTNodeKind::ArrayTypeRef) {
        auto& arrType = static_cast<ArrayTypeRef&>(*typeRef);
        return resolveArrayComElemType(arrType.elementType.get());
    }
    if (typeRef->kind != ASTNodeKind::SimpleTypeRef) return nullptr;
    auto& simple = static_cast<const SimpleTypeRef&>(*typeRef);
    if (simple.name.empty()) return nullptr;
    // 工程内同名类优先于类型库 (与 cgen_decl_var 的前期绑定登记口径一致)。
    if (!projectClassNameOf(simple.name).empty()) return nullptr;
    const Symbol* sym = lookupTypeQualified(simple.name);
    if (sym && (sym->kind == SymbolKind::ComClass
                || sym->kind == SymbolKind::ComInterface)) {
        return sym;
    }
    return nullptr;
}

} // namespace vb6c3
