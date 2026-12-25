#include "backend/cgen.hpp"
#include <algorithm>
#include <cctype>
#include <iostream>
#include <functional>

namespace vb6c3 {

// --- cgen_localdecl.cpp: 局部声明与提升 (Option/Dim/Const/hoist) ---

// 账 #305 §B218 (甲) 第一百六十刀: 这一问只许住在这里 (声明口), 站点调用。
bool CCodeGen::wantsStaticLocalStorage(const VariableDecl& var) const {
    return var.isStatic || inStaticProc_;
}

// 账 #305 §B218 (甲) 第一百六十四刀: 「拿指针本身当首建守卫」那一块的形状只许住在这里。
// Static 那一档与序言那一档共用 —— 两处成因不同, 下限同一个: 那一发创建每调用只许落地一次。
void CCodeGen::emitArrayCarrierGuardedCreate(const std::string& cName,
                                             const std::string& initCode,
                                             const std::string& why) {
    c_.emitLine("if (" + cName + " == NULL) {  /* 账 #305 (甲) 腿⑤ " + why + " */");
    c_.indent();
    c_.emitLine(cName + " = " + initCode + ";");
    c_.dedent();
    c_.emitLine("}");
}

// 账 #305 §B218 (甲) 第一百六十刀: 数组载体声明那一发的形状只许住在这里。
void CCodeGen::emitArrayCarrierDecl(const std::string& cType, const std::string& cName,
                                    const std::string& initCode, bool staticStorage,
                                    bool declaredInPrelude) {
    if (declaredInPrelude) {
        emitArrayCarrierGuardedCreate(cName, initCode,
            "第一百六十四刀: 声明在序言, 这一站只在第一次走到时建");
        return;
    }
    if (!staticStorage) {
        c_.emitLine(cType + "* " + cName + " = " + initCode + ";");
        return;
    }
    c_.emitLine("static " + cType + "* " + cName + " = NULL;");
    if (initCode == "NULL") return;
    emitArrayCarrierGuardedCreate(cName, initCode,
        "第一百六十刀: Static 那一格只在第一次进来建");
}

// 账 #305 §B218 (甲) 第一百六十四刀: 「这枚载体在 C 里是哪一档描述符指针」只许答在这里 ——
// 序言那一发与原位那三支共用同一个答案 (答错 = 拿 1D 的指针去接 ND 的创建, cl C2440)。
std::string CCodeGen::arrayCarrierCType(const VariableDecl& var) {
    return var.dimensions.size() >= 2 ? "vb6_SafeArrayND" : "vb6_SafeArray1D";
}

// 序言那一发的形状: 只有指针、没有创建 (创建留在原位)。存储级那一问照旧单独问
// wantsStaticLocalStorage —— 少问一条, 嵌在块里的 `Static q(5)` 就掉回「每调用换一块」那一档。
void CCodeGen::emitArrayCarrierPreludeDecl(const VariableDecl& var) {
    c_.emitLine((wantsStaticLocalStorage(var) ? "static " : "") + arrayCarrierCType(var)
                + "* " + cIdent(var.name) + " = NULL;");
}

void CCodeGen::visit(OptionStmt& node) {
    // P18-C: Option Compare Text/Binary
    if (node.optionKind == OptionKind::CompareText) {
        c_.emitLine("g_vb6_optionCompareText = 1; /* Option Compare Text */");
    } else if (node.optionKind == OptionKind::CompareBinary) {
        c_.emitLine("g_vb6_optionCompareText = 0; /* Option Compare Binary */");
    }
    // Option Explicit / Option Base 不影响C代码生成
}

void CCodeGen::visit(LocalDeclStmt& node) {
    // Fix 086: 已在过程序言处提升声明的节点, 原位置跳过
    if (hoistedLocalDeclSet_.count(&node)) return;
    emitLocalDeclCode(node);
}

void CCodeGen::emitLocalDeclCode(LocalDeclStmt& node) {
    if (!node.decl) return;

    switch (node.decl->kind) {
        case ASTNodeKind::MultiDecl: {
            // Fix 152d: 过程体内逗号声明 (`Static hFindFile As LongPtr,
            // AttributesCache As VbFileAttribute` / `Dim a, b As Long` 等) 由
            // parseVariableDeclList 返回 MultiDecl。模块级 MultiDecl 在 parseModule
            // 已展平, 但体级 LocalDeclStmt 仍携 MultiDecl → 原 switch 无此分支 →
            // "unhandled" → 变量从不声明 → 后续引用 C2065。逐子声明展开。
            auto& md = static_cast<MultiDecl&>(*node.decl);
            for (auto& child : md.declarations) {
                if (!child) continue;
                LocalDeclStmt sub(md.loc, std::move(child));
                emitLocalDeclCode(sub);
            }
            return;
        }
        case ASTNodeKind::VariableDecl: {
            auto& var = static_cast<VariableDecl&>(*node.decl);
            std::string cName = cIdent(var.name);

            // P8.1: 局部数组声明 (支持多维)
            if (!var.dimensions.empty()) {
                Vb6Type elemType = resolveArrayElemType(var.asType.get());
                std::string saElemType = mapSaElemType(elemType);
                // §11.232 (第二百五十刀): 定长串数组 (`Dim a(1 To 2) As String * 5`) 的元素宽度。
                // 元素档已是 String (resolveArrayElemType), 这里把**出厂值**按定长串口径铺
                // (创建口 vb6_SafeArrayCreate1D/ND_FixedStr 逐格填 N 个 NUL, 真机 P363 C1)。
                // 宽度表达式同时登记到 fixedStrArrayElemLen_, 赋值站与 Len/LSet 靠它收口。
                std::string fsFillLen;
                if (var.asType && var.asType->kind == ASTNodeKind::FixedStringTypeRef) {
                    emitExpr(*static_cast<FixedStringTypeRef&>(*var.asType).length);
                    fsFillLen = lastExpr_;
                }
                // Bug4-Fix: UDT数组
                std::string udtCType = resolveArrayUdtElemCType(var.asType.get());
                bool isUdtArr = !udtCType.empty();
                int dimCount = (int)var.dimensions.size();
                // 账 #305 §B218 (甲) 第一百六十四刀: 名字先算下来 —— 序言那一发写的、注册那一段读的是
                // 同一枚; declaredInPrelude 只问提升那一位主人写的名单, 原位不许自己再推形状。
                std::string lower = var.name;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                const bool declaredInPrelude = preludeArrayCarriers_.count(lower) > 0;

                if (dimCount == 1) {
                    // 一维数组: 保持原有1D代码
                    auto& dim = var.dimensions[0];
                    std::string lBound = "0";
                    std::string uBound = "0";
                    if (dim.lower) {
                        emitExpr(*dim.lower);
                        lBound = std::move(lastExpr_);
                    }
                    if (dim.upper) {
                        emitExpr(*dim.upper);
                        uBound = std::move(lastExpr_);
                    }
                    std::string initCode;
                    if (isUdtArr) {
                        initCode = "vb6_SafeArrayReDim1D_Udt((int32_t)sizeof(" + udtCType + "), " + lBound + ", " + uBound + ")";
                    } else if (!fsFillLen.empty()) {
                        initCode = "vb6_SafeArrayCreate1D_FixedStr(" + lBound + ", " + uBound + ", " + fsFillLen + ")";
                    } else {
                        initCode = "vb6_SafeArrayCreate1D(" + saElemType + ", " + lBound + ", " + uBound + ")";
                    }
                    emitArrayCarrierDecl(arrayCarrierCType(var), cName, initCode,
                                         wantsStaticLocalStorage(var), declaredInPrelude);
                } else {
                    // 多维数组: 使用ND运行时
                    std::string boundsVar = "_bounds_" + cName;
                    c_.emitLine("vb6_SafeArrayBound " + boundsVar + "[] = {");
                    c_.indent();
                    for (int d = 0; d < dimCount; d++) {
                        auto& dim = var.dimensions[d];
                        std::string lb = "0", ub = "0";
                        if (dim.lower) { emitExpr(*dim.lower); lb = std::move(lastExpr_); }
                        if (dim.upper) { emitExpr(*dim.upper); ub = std::move(lastExpr_); }
                        std::string trailing = (d < dimCount - 1) ? "," : "";
                        // vb6_SafeArrayBound = {lLbound, cElements}
                        // cElements = uBound - lBound + 1 (VB6 "0 To 3" has 4 elements)
                        c_.emitLine("{" + lb + ", (" + ub + " - " + lb + " + 1)}" + trailing);
                    }
                    c_.dedent();
                    c_.emitLine("};");
                    std::string initNd = !fsFillLen.empty()
                        ? ("vb6_SafeArrayCreateND_FixedStr(" + std::to_string(dimCount) + ", " + boundsVar
                           + ", " + fsFillLen + ")")
                        : ("vb6_SafeArrayCreateND(" + saElemType + ", " + std::to_string(dimCount)
                           + ", " + boundsVar + ")");
                    emitArrayCarrierDecl(arrayCarrierCType(var), cName, initNd,
                                         wantsStaticLocalStorage(var), declaredInPrelude);
                }

                // 注册到已知数组集合 (lower 已在分支头上算好)
                knownArrays_.insert(lower);
                arrayElemTypes_[lower] = elemType;
                arrayDimCounts_[lower] = dimCount;
                if (!fsFillLen.empty()) fixedStrArrayElemLen_[lower] = fsFillLen;  // §11.232
                if (elemType == Vb6Type::Byte) knownByteArrayVars_.insert(lower);
                // Fix 055: 注册UDT数组元素C类型
                {
                    std::string udtCType = resolveArrayUdtElemCType(var.asType.get());
                    if (!udtCType.empty()) arrayUdtElemTypes_[lower] = udtCType;
                }
                // Fix 192: 注册类数组元素类名 (静态数组 `Dim s(1) As ShapeAct`)
                {
                    std::string cls = resolveArrayClassElemType(var.asType.get());
                    if (!cls.empty()) arrayClassElemTypes_[lower] = cls;
                    if (const Symbol* comElem = resolveArrayComElemType(var.asType.get()))
                        arrayComElemTypes_[lower] = comElem;
                    // 账 #305 §B218 (甲) 第一百五十二刀立的那位登记口; 第一百五十六刀放宽到
                    // **每一档**局部数组 (认不出元素类的也登记, 只是不交回元素), 闸一条不少:
                    // Static 那一格跨调用活着, 出口放手 = 下次进来读已释放块。
                    if (!var.isStatic && !inStaticProc_) {
                        trackArrayCarrierForRelease(cIdent(var.name), var.name);
                    }
                }
                knownLocalVars_.insert(lower);
                break;
            }

            // P8.1: 动态数组声明: Dim arr() As Long → 默认1D, ReDim时可能升级
            if (var.isDynamicArray) {
                Vb6Type elemType = resolveArrayElemType(var.asType.get());
                // Fix 084aa: #undef 防宏污染 — 模块常量被生成 #define 宏 (如 cStartUp 的
                // #define K (vb6_BSTR_FromStr(...))), 同名局部变量声明会被宏展开破坏.
                // 局部变量总是遮蔽模块常量, #undef 是安全且正确的.
                // 富贵竹 FIX-004: 影子名宏 (模块级非 Public 撞名副本) 不能 #undef ——
                // 否则本 TU 之后的模块级裸名引用失去换绑 → C2065。同名局部用块作用域
                // 遮蔽影子名, C 合法且正是 VB6「局部 Dim 遮蔽模块级 Dim」语义。
                if (!isShadowForcedVarName(var.name)) c_.emitLine("#undef " + cName);
                // Fix 092w: Dim arr() As Byte = <初始化表达式> — twinbasic 兼容.
                // 动态数组初值来自字符串/StrConv 时改用字节数组 helper 生成内容,
                // 否则保持 NULL 待 ReDim/赋值.
                std::string dynInit = "NULL";
                if (var.initializer && elemType == Vb6Type::Byte) {
                    emitExpr(*var.initializer);
                    dynInit = rewriteByteArrayValue(lastExpr_);
                }
                // 动态那一档整条声明本来就在序言 (Fix 086) ⇒ 没有「声明与创建分两腿」这一形。
                emitArrayCarrierDecl(arrayCarrierCType(var), cName, dynInit,
                                     wantsStaticLocalStorage(var), false);

                // 注册到已知数组集合
                std::string lower = var.name;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                knownArrays_.insert(lower);
                arrayElemTypes_[lower] = elemType;
                arrayDimCounts_[lower] = 1;  // 动态数组默认1D
                if (elemType == Vb6Type::Byte) knownByteArrayVars_.insert(lower);
                // Fix 055: 注册UDT数组元素C类型
                {
                    std::string udtCType = resolveArrayUdtElemCType(var.asType.get());
                    if (!udtCType.empty()) arrayUdtElemTypes_[lower] = udtCType;
                }
                // Fix 192: 同上, 动态数组 `Dim a() As ShapeAct`
                {
                    std::string cls = resolveArrayClassElemType(var.asType.get());
                    if (!cls.empty()) arrayClassElemTypes_[lower] = cls;
                    if (const Symbol* comElem = resolveArrayComElemType(var.asType.get()))
                        arrayComElemTypes_[lower] = comElem;
                    // 账 #305 §B218 (甲) 第一百五十二刀立的那位登记口; 第一百五十六刀放宽到
                    // **每一档**局部数组 (认不出元素类的也登记, 只是不交回元素), 闸一条不少:
                    // Static 那一格跨调用活着, 出口放手 = 下次进来读已释放块。
                    if (!var.isStatic && !inStaticProc_) {
                        trackArrayCarrierForRelease(cIdent(var.name), var.name);
                    }
                }
                knownLocalVars_.insert(lower);
                break;
            }

            // 账 #118: 局部的名字与**模块级定长串**同名时构成遮蔽 —— 必须先把过程入口
            // 从 moduleFixedStringLen_ 恢复进来的那条撤掉, 否则 `Private gT As String * 5`
            // 的模块里写 `Dim gT As String` (普通动态串), 后面每句 `gT = ...` 都会被
            // 按 5 位收口。定长的那一种在本函数后面 (FixedStringTypeRef 分支) 会重新登记,
            // 故这里只在"不是定长串"时才撤。
            {
                std::string fsShadow = var.name;
                std::transform(fsShadow.begin(), fsShadow.end(), fsShadow.begin(), ::tolower);
                if (!(var.asType && var.asType->kind == ASTNodeKind::FixedStringTypeRef))
                    knownFixedStringLen_.erase(fsShadow);
            }

            std::string cType = mapTypeRef(var.asType.get());

            // 记录变量类型集合 (用于Debug.Print和COM解封类型推断)
            if (cType == "BSTR") {
                std::string lower = var.name;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                knownBstrVars_.insert(lower);
            } else if (cType == "uint8_t") {
                // 账 #123: As Byte 的 C 型就是 uint8_t, 上面任何一支都不匹配 ⇒ 以前谁也没登记它
                std::string lower = var.name;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                knownByteVars_.insert(lower);
            } else if (Vb6Type ni032 = narrowIntTypeOfCType(cType); ni032 != Vb6Type::Unknown) {
                // ai/032: SByte/UInteger/ULong/ULongLong 的局部 Dim —— C 型
                // (int8_t/uint16_t/uint32_t/uint64_t) 不在上面任何一支, 不登记就
                // 看不见 (局部变量在 symTab_ 里不可达)。
                std::string lower = var.name;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                knownNarrowIntVars_[lower] = ni032;
            } else if (cType == "int64_t") {
                // ai/032 rev2: `Dim x As LongLong` 的局部变量**以前谁也没登记**
                // (int64_t 不在上面任何一支, narrowIntTypeOfCType 只认新四档) ——
                // 于是 inferExprType(x) 答 Variant, 混算的结果类型被问成 Variant,
                // 再看 C 表达式 `(uint64 + int64)` 经 vb6_VariantFromValue 装箱时撞上
                // `unsigned long long: vb6_VariantLong` 那个 32 位有符号兜底 ——
                // 实测 `CStr(u64 + i64)` (u64=2^32, i64=-1) 打成 -1 (应 4294967295),
                // `u64 - i64` 打成 1。这正是 test_vbnet_ext 的 VE-mix-u64-* 两条。
                // 归到这张表是"能看见"的最小口子: inferExprType 与
                // isDefinitelyVariantExpr 都只问这一张, 消费点各按 Vb6Type 分档
                // (CStr / Debug.Print 的 LongLong 档见 cgen_expr_call_conv_cstr.inc
                // 与 cgen_call.cpp)。形参/返回槽仍按原样 (不在本次范围)。
                std::string lower = var.name;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                knownNarrowIntVars_[lower] = Vb6Type::LongLong;
            } else if (cType == "int32_t" || cType == "int16_t" || cType == "VBABOOL") {
                std::string lower = var.name;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                knownLongVars_.insert(lower);
                // ai/022 W1: 另登记一份布尔 (口径同 Fix 175 的 Date), 消费点先判它
                if (resolveArrayElemType(var.asType.get()) == Vb6Type::Boolean)
                    knownBoolVars_.insert(lower);
                // ai/009 5.10: 另登记一份 Integer, 收窄检查才分得出 16 位范围
                if (resolveArrayElemType(var.asType.get()) == Vb6Type::Integer)
                    knownIntVars_.insert(lower);
            } else if (cType == "intptr_t") {
                // Bug #2 fix: LongPtr变量注册到独立集合
                std::string lower = var.name;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                knownLongPtrVars_.insert(lower);
            } else if (cType.find("vb6_ComIface_") == 0 || cType.find("vb6_ComIface_") != std::string::npos) {
                // Fix 082: COM interface pointer variables are also pointer-sized on x64
                std::string lower = var.name;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                knownLongPtrVars_.insert(lower);
                if (cType.find("Picture") != std::string::npos) knownPictureVars_.insert(lower);  /* b910: StdPicture 折 Handle */
            } else if (cType == "vb6_VARIANT") {
                // P8.4: 记录Variant类型全局变量
                std::string lower = var.name;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                knownVariantVars_.insert(lower);
            }

            // 记录Object类型变量名 (COM后期绑定)
            if (cType == "void*") {
                std::string lower = var.name;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                // b917: `Dim p As StdPicture/Picture/IPictureDisp` 的 C 槽也是 void*。
                // 登记进 knownPictureVars_，packLetValueArg 才能把它按 VT_DISPATCH 交给
                // ByRef Variant 属性形参（否则按 BSTR 兜底 → 0xC0000005）。
                if (var.asType && var.asType->kind == ASTNodeKind::SimpleTypeRef) {
                    std::string tn917 = Symbol::toLower(
                        static_cast<SimpleTypeRef&>(*var.asType).name);
                    if (tn917 == "stdpicture" || tn917 == "picture"
                        || tn917 == "ipicturedisp") {
                        knownPictureVars_.insert(lower);
                    }
                }
                // 项目类实例 (Dim b As Button / Dim WithEvents b As Button) 的 C 类型同样
                // 是 void*, 但它不是 COM 后期绑定对象, 方法调用必须走直接分发
                // (vb6_Button_DoClick(...)). 若误注册进 knownObjectVars_, cgen_expr 的
                // "优先级1" 会把它当 IDispatch 处理, 生成 vb6_ComCall(b, L"DoClick", ...)
                // → 对纯 C 结构体解引用 vtable → 运行期 0xC0000005.
                // 注意: 本处先于下方 knownClassVars_ 注册, 故直接查类符号判断.
                bool isProjectClassVar = false;
                if (var.asType && var.asType->kind == ASTNodeKind::SimpleTypeRef) {
                    auto& st = static_cast<SimpleTypeRef&>(*var.asType);
                    auto* clsSym = lookupTypeQualified(st.name);
                    if (clsSym && clsSym->kind == SymbolKind::Class) isProjectClassVar = true;
                }
                if (!isProjectClassVar) {
                    knownObjectVars_.insert(lower);
                    // §11.280: 本过程 Object 表只收字面声明为 `Object` 的槽（枚举/未知类型在 C 侧
                    // 同样是 void*，但它们在二元运算里是整数，不是对象值站）。
                    if (var.asType && var.asType->kind == ASTNodeKind::SimpleTypeRef) {
                        std::string tn280 = static_cast<SimpleTypeRef&>(*var.asType).name;
                        std::transform(tn280.begin(), tn280.end(), tn280.begin(), ::tolower);
                        if (tn280 == "object") procObjectVars_.insert(lower);
                    }
                    // 账 #305 §11.109 (第一百二十七刀): 腿④ 的第四档 —— 局部泛对象槽在正常
                    // 出口放手。修前这一格不在 slotsToRelease_ 里 (只有接口 / 工程类 / 载体),
                    // 于是 `Dim o As Object` 握着的包装器与它那一枚类引用一起漏掉
                    // (实测: 过程里现造现丢, 循环三次一枚 Terminate 都不打)。
                    // 只认声明名就是 `Object` 的那一档 (窗体/控件/类实例另有主人); Static
                    // 那一格跨调用活着 (C 侧 static 存储), 出口放手 = 下次进来读已释放块。
                    bool isPlainObject = false;
                    bool isHostClassLocal = false;
                    if (var.asType && var.asType->kind == ASTNodeKind::SimpleTypeRef) {
                        const std::string declName = Symbol::toLower(
                            static_cast<SimpleTypeRef&>(*var.asType).name);
                        isPlainObject = (declName == "object");
                        /* 账 #305 §11.112 (第一百三十刀): 腿④ 扩到**宿主类局部** ——
                           内建 Collection 的载体从第一百二十九刀起自己计数 (New 时 1,
                           Set 那对出口一问), 但出口那一句 `vb6_ReleaseObject` 只发给
                           `As Object` ⇒ `Dim c As New Collection` 出作用域仍不退,
                           载体与元素一起漏 (实测 .temp/k129 A2 = 0)。
                           只收这两个名字: 它们的 C 侧槽是 void*、且是我们自己实现的宿主类
                           (Dictionary 是**类型化接口** vb6_ComIface_IDictionary*, 不走这一
                           臂, 在册下一刀)。 */
                        isHostClassLocal = (declName == "collection");
                    }
                    if ((isPlainObject || isHostClassLocal) && !var.isStatic && !inStaticProc_ && !var.isWithEvents) {
                        trackLateObjSlotForRelease(cIdent(var.name));
                    }
                }
            }

            // P6.3: 记录前期绑定COM变量 (Dim x As FileSystemObject)
            // 查找类型名是否对应ComClass符号
            if (var.asType && var.asType->kind == ASTNodeKind::SimpleTypeRef) {
                auto& simple = static_cast<SimpleTypeRef&>(*var.asType);
                auto* comSym = lookupModuleDotted(simple.name);
                if (comSym && (comSym->kind == SymbolKind::ComClass || comSym->kind == SymbolKind::ComInterface)) {
                    std::string lower = var.name;
                    std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                    // Fix <vbeclipse>-2: 本工程有同名类模块 ⇒ 局部变量是**原生**工程类实例
                    // (VB6: 工程内定义优先于引用库; 类型库自动加载注进来的内建 coclass
                    // isExternal=false, 不能当外部 OCX 处理). 判据 = projectClassNameOf,
                    // 与 mapTypeRef / cgen_decl_func.cpp 同源.
                    const std::string projClsLoc = projectClassNameOf(simple.name);
                    if (!projClsLoc.empty()) {
                        knownClassVars_[lower] = projClsLoc;
                        // 账 #305 §B218 (甲) 腿④: 过程级那一格才登记; Static / Static Sub 里
                        // 那一格跨调用活着 (C 侧发的是 static 存储), 出口放手 = 下次进来读已释放块。
                        if (!var.isStatic && !inStaticProc_) {
                            trackClassSlotForRelease(cIdent(var.name), projClsLoc);
                        }
                        knownObjectVars_.erase(lower);
                        if (var.isNew) knownNewVars_[lower] = cIdent(projClsLoc);
                    } else {
                    knownTypedComVars_[lower] = comSym;
                    // 从后期绑定集合中移除 (优先前期绑定)
                    knownObjectVars_.erase(lower);
                    // 账 #305 §11.113 (第一百三十一刀) / §11.114 (第一百三十二刀): 腿④ 宿主类
                    // 局部档第二格 —— 类型化 COM 接口槽 (`vb6_ComIface_I<X>*`), 不经过上面
                    // void* 那条臂 (§11.112 那一格只收到 Collection)。
                    //
                    // 第一百三十一刀只收了内建 Dictionary 一个名字; 本刀放开到**所有类型化 COM
                    // 接口 / ComClass 局部**: 三条赋值路 (`Set x = New …`、`Set x = CreateObject(…)`、
                    // `Set x = <字段/对象途径>` 与调用返回) 在发码里都是**取所有权或 AddRef**
                    // (实测 .temp/k132: New 发 vb6_NewObject、CreateObject 发 vb6_ComCreateTyped、
                    // 字段取发 vb6_ComAddRefDispatch), 所以出口放手成对。
                    // 出口那一发与泛对象档同一形状 (vb6_ReleaseObject((void**)&x)): Set 那一站
                    // 退旧值用的就是它, 实参类型对得上; 真是 IDispatch 才 Release
                    // (vb6_ComIsDispatchable 那一问把关)。
                    // 同一条闸: Static / Static Sub 里那一格跨调用活着, 出口放手 = 下次进来读已释放块。
                    // 在册例外 (与泛对象档同一条边界): 这一格的**地址**交给外部 Declare 那一格 ——
                    // 写它的一站在计数系统外面, 出口那发就是无对价的退。
                    if (!var.isStatic && !inStaticProc_ && !var.isWithEvents) {
                        trackLateObjSlotForRelease(cIdent(var.name));
                    }
                    }
                }
            }

            // 记录double/single类型变量名 (用于Debug.Print浮点输出)
            if (cType == "float") {
                std::string lower = var.name;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                knownSingleVars_.insert(lower); knownDoubleVars_.insert(lower);   // Fix 117c: VT_R4
            } else if (cType == "double") {
                std::string lower = var.name;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                knownDoubleVars_.insert(lower);
                // Fix 175: `Dim d As Date` 在 C 层同为 double, 只按 C 类型串登记时
                // inferExprType 只会回 Double → Print/拼接走 vb6_CStrDbl → 打出序列号。
                if (resolveArrayElemType(var.asType.get()) == Vb6Type::Date)
                    knownDateVars_.insert(lower);
                // §11.158 第一百七十五刀: `Dim c As Currency` 在 C 层同为 double,
                // 另登记才能让赋值站认出「定点 4 位」(currencyAssignWrap)。
                if (resolveArrayElemType(var.asType.get()) == Vb6Type::Currency)
                    knownCurrencyVars_.insert(lower);
            }

            // 记录类类型变量名, 默认值用NULL
            bool isLocalClassType = false;
            bool isLocalUdtType = false;
            bool isLocalEnumType = false;  // Fix 010q
            bool isLocalComIfaceType = false;
            bool isLocalVb6IfaceType = false;  // P6.4: VB6接口引用
            bool isLocalIvrefType = false;     // tB Interface 契约 (B04): 薄指针接口变量
            if (var.asType && var.asType->kind == ASTNodeKind::SimpleTypeRef) {
                auto& simple = static_cast<SimpleTypeRef&>(*var.asType);
                auto* clsSym = lookupModuleDotted(simple.name);
                // Fix <vbeclipse> rev7: **工程类名表兜底** —— 与 mapTypeRef 上移同一根因。
                // `Dim l_View As View` (modSubClass.bas:93) / `Dim l_Folder As Folder`
                // (ucPerspective.ctl 20+ 处) 里, 跨模块工程类在当前模块符号表**查不到
                // Class 符号** (driver 只把工程类名注入 projClassNames_), 于是
                // isLocalClassType 假 → 不进 knownClassVars_ → 该变量在成员访问时被
                // 当"模块限定符" → `l_View.View.hWnd` 发成 `vb6_View_prop_get_View.hWnd`
                // (丢了实参) → C2224 ".hWnd 左侧必须具有结构/联合类型" ×44。
                // 判据共用 projectClassNameOf (与 mapTypeRef / cParamClassPtrType 同源),
                // 不新增第二套"算不算工程类"的判断。
                std::string localProjCls;
                if (!clsSym || clsSym->kind != SymbolKind::Class) {
                    localProjCls = projectClassNameOf(simple.name);
                }
                if ((clsSym && clsSym->kind == SymbolKind::Class) || !localProjCls.empty()) {
                    const std::string localClsName =
                        localProjCls.empty() ? clsSym->name : localProjCls;
                    const bool localIsInterface =
                        clsSym && clsSym->kind == SymbolKind::Class && clsSym->isInterface;
                    std::string lower = var.name;
                    std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                    // tB Interface 契约 (B04): 新式接口变量 -> knownIvrefVars_ + NULL 初值
                    if (!ivrefCType(simple.name).empty()) {
                        knownIvrefVars_[lower] = simple.name;
                        isLocalIvrefType = true;
                        // B05: 过程级接口变量在正常出口处 Release 自己那一份引用。
                        // 账 #305 §B218 第一百三十三刀: 这一站与上面两条工程类腿 (第 268 / 342 行) 共用
                        // **同一道闸** —— Static / Static Sub 里那一格 C 侧发的是 static 存储, 槽跨调用还
                        // 活着, 出口放手 = 下一次进来读已释放块 (实测: 一枚 `Static sv As IB448` 调四次,
                        // 第三次出口就把还有人握着的实例退到 0, 第四次 0xC0000374)。
                        if (!var.isStatic && !inStaticProc_) {
                            trackIvrefLocalForRelease(cIdent(var.name));
                        }
                    } else if (localIsInterface) {
                        // P6.4: 接口类 → knownIfaceVars_ (而非 knownClassVars_)
                        knownIfaceVars_[lower] = localClsName;
                        isLocalVb6IfaceType = true;
                    } else {
                        // Fix 010r-10: map赋值, 存储类名以便方法分发时查找
                        knownClassVars_[lower] = localClsName;
                        // blade-458: 投影按名表跨过程不清空; 本过程同名局部是工程类实例时,
                        // 必须撤掉前面过程把同名登记成 COM 接口/对象的那几档, 否则
                        // oHandler.Init 这类类方法调用会优先走 COM 晚绑定 (`vb6_ComCall`)。
                        knownTypedComVars_.erase(lower);
                        knownIfaceVars_.erase(lower);
                        knownIvrefVars_.erase(lower);
                        knownObjectVars_.erase(lower);
                        isLocalClassType = true;
                        // 账 #305 §B218 (甲) 腿④: 同上, Static 那一档不登记 (窗体不在这一档:
                        // 窗体槽走 knownFormModuleNames_ 那条访问器路, 压根不是 vb6_cls_F* 槽)。
                        if (!var.isStatic && !inStaticProc_) {
                            trackClassSlotForRelease(cIdent(var.name), localClsName);
                        }
                        // P14.3.1: Dim As New自动实例化
                        if (var.isNew) {
                            knownNewVars_[lower] = cIdent(localClsName);
                        }
                    }
                }
                // As New 内建宿主类 Collection (无 Class 符号) → 惰性实例化
                if (var.isNew) {
                    std::string tn = simple.name;
                    std::transform(tn.begin(), tn.end(), tn.begin(), ::tolower);
                    if (tn == "collection") {
                        std::string lower = var.name;
                        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                        knownNewVars_[lower] = "Collection";
                    }
                }
                // C30-10 第三十刀: `Dim x As New <外部 ProgID>`（如 VBScript.RegExp）。
                // 局部声明这条路上，带点的未解析名字既不是 Class/工程类，也不是
                // ComClass/Collection/窗体 ⇒ 以前**一条惰性实例化都不发**（实测 --emit-c：
                // 只有 `void* r = NULL;`，随后 Pattern/Test 全打 [C3_LATEBIND_MISS]）。
                // 按 VB6 `New <ProgID>` 语义登记成 ProgID 档，守卫处发 vb6_NewObject。
                if (var.isNew && simple.name.find('.') != std::string::npos
                    && (!clsSym || (clsSym->kind != SymbolKind::Class
                                    && clsSym->kind != SymbolKind::ComClass
                                    && clsSym->kind != SymbolKind::ComInterface))) {
                    std::string lower = var.name;
                    std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                    knownNewVars_[lower] = simple.name;
                    knownNewProgIdVars_[lower] = simple.name;
                }
                // Fix <vbeclipse> rev27: `Dim X As New <窗体名>` —— 窗体**也**要自动实例化。
                //
                // 症状链 (play78 --arch x86 实测, 探针 PC/PA 逐条对齐):
                //   frmMain.frm:516 `Dim frmBrowser As New frmEditorBrowser` 只发成
                //     `void* frmBrowser = 0;` —— **一条实例化守卫都没有**, 于是
                //     frmBrowser / frmText 恒为 NULL。随后 Form_Load 里
                //     `ucPerspective1.OpenEditor frmBrowser` 把 NULL 传进
                //     ucPerspective.OpenEditor → `View.View = Editor` 存成 NULL
                //     (探针 `PC ADDEditor ... m_View=00000000` 是直接铁证)
                //     ⇒ 这两个编辑器 View 进 m_FolderViews 后是**空壳**
                //     (探针 `have=<FolderId_1> m_View=00000000`)
                //     ⇒ ShowView 匹配到它们时 `.Visible = True` 写不进去
                //     ⇒ ViewArea_Resize 的 `If .Visible Then .Move` 闸门对它们永闭
                //     ⇒ 视图窗体停在 0x0 / 设计期尺寸 ⇒ **停靠面板空白**。
                //
                // 为什么漏: 上面三条注册路径 (Class 符号 / projectClassNameOf /
                // ComClass / Collection) **全都不含窗体** —— 窗体在符号表里既不是
                // Class 也不是 ComClass, driver 只把窗体名注入 knownFormModuleNames_
                // (见 setFormModuleNames), 于是 `var.isNew` 为真却没人登记,
                // 守卫永不发出。**判据必须是 knownFormModuleNames_**, 与
                // cgen_expr_ident_symbol.inc:39 (窗体名当值 → vb6_form_hwnd_<F>())
                // 同源, 不新增第二套"算不算窗体"的判断。
                //
                // 发什么表达式: 窗体没有 vb6_cls_<F>_New(), 它的运行时入口是
                // cgen_form_ctrl_registry.inc:86 发的访问器
                //   `void* vb6_form_hwnd_<F>(void) { if (!hwnd) vb6_form_load_<F>(); ... }`
                // 它**首次引用即隐式 Load** (建窗 + Form_Load, 不显示), 正是
                // VB6 `New frmEditorBrowser` 的语义。该函数已在被引用窗体的 .h 里
                // 声明 (cgen_form_ctrl_registry.inc:84), 且引用方 .c 已 include
                // 那个 .h (frmMain.c 就 include 了 frmEditorText.h), 无需新增原型。
                //
                // ⚠ 必须**最后**登记 (覆盖前面可能的误判): 窗体名若同时命中工程类名
                //   (同名 .cls + 同名 .frm), VB6 里窗体与类同空间冲突本就非法, 取窗体
                //   更贴近本工程实际。lower != knownFormName_ 的自引用不登记 ——
                //   `Dim frmMain As New frmMain` 在 Form_Load 里是死循环, 本工程没有。
                if (var.isNew) {
                    std::string formName = simple.name;
                    std::string formLower = formName;
                    std::transform(formLower.begin(), formLower.end(), formLower.begin(), ::tolower);
                    if (knownFormModuleNames_.count(formLower) && formLower != knownFormName_) {
                        std::string varLower = var.name;
                        std::transform(varLower.begin(), varLower.end(), varLower.begin(), ::tolower);
                        knownNewFormVars_[varLower] = cIdent(simple.name);
                    }
                }
                if (clsSym && (clsSym->kind == SymbolKind::ComClass || clsSym->kind == SymbolKind::ComInterface)) {
                    isLocalComIfaceType = true;
                    // Fix 090v-com: 前期绑定COM变量C类型缓存 (供 As New 守卫转型)
                    {
                        std::string lower = var.name;
                        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                        knownTypedComVarCType_[lower] = cType;
                    }
                    // Fix 090v-com: Dim As New ComClass 局部变量自动实例化守卫
                    // (clsSym->kind==Class 分支不含 COM 类, 这里补注册, 否则 json.Version 永为 NULL)
                    if (var.isNew && clsSym->kind == SymbolKind::ComClass) {
                        std::string lower = var.name;
                        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                        knownNewVars_[lower] = cIdent(clsSym->name);
                    }
                }
                // 检查是否是UDT类型
                auto* udtSym = lookupDotted(simple.name);
                if (udtSym && udtSym->kind == SymbolKind::UserDefinedType) {
                    isLocalUdtType = true;
                    // M22-fix: 注册到knownUdtVars_，防止成员访问被误判为模块名限定
                    std::string udtLower = var.name;
                    std::transform(udtLower.begin(), udtLower.end(), udtLower.begin(), ::tolower);
                    knownUdtVars_[udtLower] = "vb6_type_" + cIdent(udtSym->name);
                }
                // Fix 010q: 检查是否是Enum类型 (mapTypeRef映射为int32_t, 但defaultValue返回vb6_VariantEmpty())
                if (udtSym && udtSym->kind == SymbolKind::EnumType) {
                    isLocalEnumType = true;
                }
            }

            // Fix 110j: cType 已是 UDT 结构类型名 (vb6_type_X) 但符号表 lookupDotted
            // 未命中时, 仍按 UDT 处理. 否则:
            //   初始化 → `vb6_type_CHOOSECOLOR CC = 0;`      C2440 (int → struct)
            //   未注册 knownUdtVars_ → `With CC` 生成
            //                `void* w = (void*)CC;`           C2440 (struct → void*)
            // 实测: ppProgressCircular.pag 的 `Private Type CHOOSECOLOR` + ShowColor 的
            // `Dim CC As CHOOSECOLOR` / `With CC`.
            if (!isLocalUdtType && cType.rfind("vb6_type_", 0) == 0
                && cType.find('*') == std::string::npos) {
                isLocalUdtType = true;
                std::string udtLower = var.name;
                std::transform(udtLower.begin(), udtLower.end(), udtLower.begin(), ::tolower);
                knownUdtVars_[udtLower] = cType;
            }

            // Fix 233: 局部 UDT 变量**遮蔽**同名类变量 —— 与 UDT 互斥的那几张表全程
            // 不清空 (全后端无一处 .clear()), 同名条目会从别的模块/过程泄漏过来。
            // 变量名复用极常见: ComCtlsDemo ToolBar.ctl 里 `NewButton` 既是
            // `Friend Sub FButtonsAdd(ByVal NewButton As TbrButton)` 的类形参, 又是
            // `Friend Property Let FButtonStyle` 里的
            // `Dim OldButton As ShadowButtonStruct, NewButton As ShadowButtonStruct`。
            // 残留的 knownClassVars_["newbutton"]="TbrButton" 让 `With NewButton`
            // (cgen_with.cpp 的类分支排在 UDT 分支之前) 被当类实例, `.TBB / .fsState /
            // .fsStyle` 全走类成员分发 ⇒ C2039×33 + C2440(ShadowButtonStruct →
            // vb6_cls_TbrButton*)。局部 Dim 是**本过程**的作用域事实, 故照
            // cgen_decl_func.cpp 的 UDT 形参守卫同一口径, 把互斥条目一并擦掉。
            if (isLocalUdtType) {
                std::string udtLower = var.name;
                std::transform(udtLower.begin(), udtLower.end(), udtLower.begin(), ::tolower);
                knownClassVars_.erase(udtLower);
                knownTypedComVars_.erase(udtLower);
                knownIfaceVars_.erase(udtLower);
                knownIvrefVars_.erase(udtLower);
                knownObjectVars_.erase(udtLower);
                knownVariantVars_.erase(udtLower);
            }

            // VB6 Static变量: 跨调用持久化 → C static局部变量
            // 包括: 显式Static声明 或 Static Sub/Function内的所有局部变量
            // 账 #305 §B218 (甲) 第一百六十刀: 这一问搬进 wantsStaticLocalStorage (与数组三支同源)。
            std::string storageClass = wantsStaticLocalStorage(var) ? "static " : "";

            // Fix 010r-12c: Register non-array local variable to knownLocalVars_
            // so it shadows cross-module external Public symbols with the same name.
            // (Array/dynamic-array cases already insert above; this covers all other types)
            {
                std::string lower = var.name;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                knownLocalVars_.insert(lower);
                // 账 #305 第二百四十九刀: 这一枚就是「本过程声明成非数组的局部」—— 走到这里
                // 的都不是数组/动态数组 (那两档在上面各自 return/break 前已登记 knownArrays_),
                // 所以这张表不需要第二处写入点, 也不需要"是不是数组"的再判断。
                procNonArrayLocalVars_.insert(lower);
            }

            if (var.initializer) {
                // Fix 084aa: #undef 防宏污染 (见 P8.1 动态数组处注释)
                // 富贵竹 FIX-004: 影子名宏命中时跳过 (见 P8.1 动态数组处的注)
                if (!isShadowForcedVarName(var.name)) c_.emitLine("#undef " + cName);
                emitExpr(*var.initializer);
                c_.emitLine(storageClass + cType + " " + cName + " = " + lastExpr_ + ";");
            } else {
                std::string initVal;
                if (isLocalClassType || isLocalComIfaceType || isLocalIvrefType) {
                    initVal = "NULL";  // 薄指针接口变量 (B04) 与类实例一样是裸指针
                } else if (isLocalVb6IfaceType) {
                    initVal = "{0}";  // P6.4: 接口引用 = {vtbl=NULL, obj=NULL}
                } else if (isLocalUdtType) {
                    initVal = "{0}";
                } else if (isLocalEnumType) {  // Fix 010q
                    initVal = "0";
                } else if (var.asType && var.asType->kind == ASTNodeKind::FixedStringTypeRef) {
                    // String * N: 初始化为N个空格的BSTR, LSet/RSet使用固定长度
                    auto& fs = static_cast<FixedStringTypeRef&>(*var.asType);
                    emitExpr(*fs.length);
                    std::string fsLen = lastExpr_;
                    initVal = "vb6_BSTR_FixedSTR(" + fsLen + ")";
                    // 注册定长字符串变量名→长度
                    std::string fsLower = var.name;
                    std::transform(fsLower.begin(), fsLower.end(), fsLower.begin(), ::tolower);
                    knownFixedStringLen_[fsLower] = fsLen;
                } else {
                    initVal = defaultValue(
                        var.asType && var.asType->kind == ASTNodeKind::SimpleTypeRef
                            ? typeSys_.resolveTypeName(static_cast<SimpleTypeRef*>(var.asType.get())->name)
                            : Vb6Type::Variant
                    );
                }
                // Fix 084aa: 静态局部变量初始化必须是编译期常量 (C2099).
                // vb6_VariantEmpty()/vb6_BSTR_Empty() 是函数调用, 静态初始化会报错.
                // {0} (vt=0=VT_EMPTY) 与 vb6_VariantEmpty() 语义一致; NULL 即空BSTR.
                if (!storageClass.empty()) {
                    if (initVal == "vb6_VariantEmpty()") initVal = "{0}";
                    if (initVal == "vb6_BSTR_Empty()") initVal = "NULL";
                }
                // Fix 084aa: #undef 防宏污染 (见 P8.1 动态数组处注释)
                // 富贵竹 FIX-004: 影子名宏命中时跳过 (见 P8.1 动态数组处的注)
                if (!isShadowForcedVarName(var.name)) c_.emitLine("#undef " + cName);
                c_.emitLine(storageClass + cType + " " + cName + " = " + initVal + ";");
                // Fix <vbeclipse> rev27: `Dim X As New <窗体名>` 在**声明处**实例化。
                //
                // 为什么必须在这里 (而不是等第一次引用, 像 knownNewVars_ 那样):
                //   窗体变量在符号表里是**普通 Variable**, 引用 `frmBrowser.Caption`
                //   走 MemberAccess 路径, 根本不经过 cgen_expr_ident_symbol.inc 的
                //   标识符守卫发射点 —— 实测 rev27 把守卫只加在 ident 侧时, 生成的
                //   C 里一条都没有 (`void* frmBrowser = 0;` 之后直接进 Form_Load 体)。
                //   而 VB6 语义本来就是 `Dim ... As New` **声明即构造**, 放声明处
                //   既绕开分派路径的坑, 又与 VB6 一致。
                //
                // 窗体没有 vb6_cls_<F>_New(); 运行时入口是 cgen_form_ctrl_registry.inc
                // 发的 `void* vb6_form_hwnd_<F>(void)`, 它**首次引用即隐式 Load**
                // (建窗 + Form_Load, 不显示) —— 正是 `New frmEditorBrowser` 的语义。
                // 上面 emitLocalDeclCode 已按 knownFormModuleNames_ 把 (变量名→窗体名)
                // 登记进 knownNewFormVars_, 这里只消费。
                {
                    std::string nfLower = var.name;
                    std::transform(nfLower.begin(), nfLower.end(), nfLower.begin(), ::tolower);
                    auto itNF = knownNewFormVars_.find(nfLower);
                    if (itNF != knownNewFormVars_.end() && storageClass.empty()) {
                        c_.emitLine("if (!" + cName + ") " + cName + " = (void*)vb6_form_hwnd_"
                                    + itNF->second + "();  /* Fix <vbeclipse> rev27: Dim As New <Form> */");
                    }
                }
            }
            break;
        }
        case ASTNodeKind::ConstDecl: {
            auto& con = static_cast<ConstDecl&>(*node.decl);
            std::string cType = mapTypeRef(con.asType.get());
            // Fix 091d: 无 As 类型常量按字面量推断 C 类型. 此前一律 vb6_VARIANT →
            // `const vb6_VARIANT SW_SHOWNORMAL = 1;` 非法初始化 → C2440
            // (cToolsSystem.c 11/13); 且 Variant 常量参与位运算时操作数被包装
            // vb6_VariantToLong(<字面量>) → C2440 (cDialog.c 36 BIF_USENEWUI).
            if (!con.asType && con.value
                && con.value->kind == ASTNodeKind::LiteralExpr) {
                auto& lit091d = static_cast<LiteralExpr&>(*con.value);
                switch (lit091d.literalKind) {
                    case LiteralKind::Integer:
                    case LiteralKind::Long:
                        cType = "int32_t";
                        break;
                    case LiteralKind::LongPtr:  // Fix 082: ^ 后缀 -> 指针宽度
                        cType = "intptr_t";
                        break;
                    case LiteralKind::Single:
                    case LiteralKind::Double:
                        cType = "double";
                        break;
                    case LiteralKind::String:
                        cType = "BSTR";
                        break;
                    case LiteralKind::Boolean:
                        cType = "VBABOOL";
                        break;
                    default:
                        break;
                }
            }
            // Fix 110k: 无 As 类型常量且值是**算术/比较表达式** (非字面量, Fix 091d
            // 不覆盖) 时, cType 仍是 vb6_VARIANT →
            //   `const vb6_VARIANT PItoRAD = ((double)3.141592 / (double)180);`  C2440
            // (Charts 2020 ucPieChart.ctl:1187 `Const PItoRAD = 3.141592 / 180`).
            // VB6 无类型常量取表达式结果类型, 算术式 → Double. 字符串拼接 (&) 与
            // 比较式除外 (后者少见, 维持原 Variant 行为不变).
            if (!con.asType && con.value) {
                bool numeric110k = false;
                bool stringConcat291 = false;
                if (con.value->kind == ASTNodeKind::BinaryExpr) {
                    auto& be110k = static_cast<BinaryExpr&>(*con.value);
                    // 账 §11.296: 无类型常量的值是**串拼接** (`&`) 时，VB6 的类型是 String ——
                    // C 侧再发 `const vb6_VARIANT msg = <BSTR>` 就是 C2440。
                    // 实测 filterList `ucFilterList.ctl:816 Const msg = "…" & "…"`。
                    stringConcat291 = (be110k.op == BinaryOp::Concat);
                    numeric110k = (be110k.op != BinaryOp::Concat
                                   && be110k.op != BinaryOp::Eq && be110k.op != BinaryOp::Neq
                                   && be110k.op != BinaryOp::Lt && be110k.op != BinaryOp::Gt
                                   && be110k.op != BinaryOp::Le && be110k.op != BinaryOp::Ge
                                   && be110k.op != BinaryOp::Is && be110k.op != BinaryOp::Like);
                } else if (con.value->kind == ASTNodeKind::UnaryExpr) {
                    numeric110k = true;
                }
                if (numeric110k) cType = "double";
                else if (stringConcat291) cType = "BSTR";
            }
            std::string cName = cIdent(con.name);
            // Fix 010r-12c: Register local constant to knownLocalVars_
            {
                std::string lower = con.name;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                knownLocalVars_.insert(lower);
            }
            // C30-10 第三十四刀: 局部 Const 的 Integer 档 —— 口径与 cgen_decl.cpp 的模块级
            // 那一支同源 (同一枚 isNarrowIntExpr 主人，不在这里重算)。
            {
                bool narrowConstLocal = false;
                if (con.asType) {
                    narrowConstLocal = (resolveArrayElemType(con.asType.get()) == Vb6Type::Integer);
                } else if (con.value) {
                    narrowConstLocal = isNarrowIntExpr(con.value.get());
                }
                if (narrowConstLocal) {
                    std::string lower = con.name;
                    std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                    knownIntConsts_.insert(lower);
                }
            }
            // Fix 049: Register local constant to type-specific known*Vars_ sets.
            // Same logic as Dim (cgen_decl.cpp:749-767). Without this, inferExprType
            // falls back to Variant for unknown identifiers, causing wrapToBSTR to
            // generate vb6_CStr(BSTR_const) which triggers C2440 (BSTR→VARIANT).
            {
                std::string lower = con.name;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                if (cType == "BSTR") {
                    knownBstrVars_.insert(lower);
            } else if (cType == "uint8_t") {
                    // 账 #123: 局部 Const As Byte 同 Dim 分支
                    knownByteVars_.insert(lower);
            } else if (Vb6Type ni032c = narrowIntTypeOfCType(cType); ni032c != Vb6Type::Unknown) {
                    // ai/032: 局部 Const 的四档无符号/窄整型, 同 Dim 分支
                    knownNarrowIntVars_[lower] = ni032c;
            } else if (cType == "int64_t") {
                    // ai/032 rev2: 局部 Const As LongLong —— 同 Dim 分支 (以前谁也没登记)
                    knownNarrowIntVars_[lower] = Vb6Type::LongLong;
            } else if (cType == "int32_t" || cType == "int16_t" || cType == "VBABOOL") {
                    knownLongVars_.insert(lower);
                    // ai/022 W1: 同 Dim 分支 (Const 也吃这个读数)
                    if (resolveArrayElemType(con.asType.get()) == Vb6Type::Boolean)
                        knownBoolVars_.insert(lower);
                } else if (cType == "intptr_t") {
                    // Bug #2 fix: LongPtr局部const变量注册到独立集合
                    knownLongPtrVars_.insert(lower);
                } else if (cType.find("vb6_ComIface_") != std::string::npos) {
                    // Fix 082: COM interface pointer types are pointer-sized on x64
                    knownLongPtrVars_.insert(lower);
                } else if (cType == "float") {
                    knownSingleVars_.insert(lower); knownDoubleVars_.insert(lower);   // Fix 117c: VT_R4
                } else if (cType == "double") {
                    knownDoubleVars_.insert(lower);
                } else if (cType == "vb6_VARIANT") {
                    knownVariantVars_.insert(lower);
                }
            }
            if (con.value) {
                emitExpr(*con.value);
                // Fix 010r-13: Local Const redefining Windows API macro? #undef first.
                // 必须在声明 const 变量之前 #undef, 防止名字被 <windows.h> 等头文件中的
                // 宏展开 (例: WHITE_BRUSH、MEM_COMMIT、CP_UTF8、SW_SHOWNORMAL 等
                // 都是 windows.h 中的 #define, 否则 `const int32_t WHITE_BRUSH = 0;`
                // 会被宏展开为 `const int32_t 0 = 0;` 引发 C2106).
                // #undef 对没有定义为宏的名字是空操作, 无副作用.
                // 富贵竹 FIX-004: 影子名宏命中时跳过 (否则本 TU 之后的模块级裸名
                // 引用失去换绑 → C2065; 同名局部 Const 用块作用域遮蔽影子名)。
                if (!isShadowForcedVarName(con.name)) c_.emitLine("#undef " + cName);
                c_.emitLine("const " + cType + " " + cName + " = " + lastExpr_ + ";");
            }
            break;
        }
        default:
            c_.emitLine("/* unhandled LocalDeclStmt: " + std::string(node.decl->kindName()) + " */");
            break;
    }
}

} // namespace vb6c3

