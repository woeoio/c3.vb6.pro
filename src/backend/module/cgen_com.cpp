#include "backend/cgen.hpp"
#include <algorithm>
#include <cctype>
#include <iostream>
#include <functional>
#include "semantics/interface_sig.hpp"  // 账 #305 新账 #489: ifaceSlotKeyNamed (legacy 槽键与 D2 同源的位主人)

namespace vb6c3 {

// 账 #305 §11.133: 字段声明的类型名就是 `Object` 那把字面量? (`As <工程接口>` 也落在
// `void*`那一形里, 但它们不是本刀的靶 —— 接口视图那一枚从来没 AddRef 过, 出厂 Release
// 就是越权, k175 的 `m_lv` 正是那一格, 也正是不动它的理由。)
static bool isObjectTypeName(const std::string& n) {
    static const char k[] = "object";
    if (n.size() != 6) return false;
    for (size_t i = 0; i < 6; ++i) {
        if (std::tolower((unsigned char)n[i]) != k[i]) return false;
    }
    return true;
}

// target 文本可能自带 `/* ... */` 类字段注记 (如 cNode->Parent 后面那一段尾部注记);
// 把它整段嵌进本文件的块注释 ⇒ C 注释不可嵌套, 内层 `*/` 提前闭合外层, 后续代码裸露成
// 语法错误 (ucTreeView Node.c:460 / Form4.c:384/395/404 实证)。注释文本里只保留纯表达式。
static std::string commentStripBlockComments(const std::string& s) {
    std::string out;
    size_t i = 0;
    while (i < s.size()) {
        if (s.compare(i, 2, "/*") == 0) {
            size_t e = s.find("*/", i + 2);
            if (e == std::string::npos) break;
            i = e + 2;
            continue;
        }
        out.push_back(s[i++]);
    }
    while (!out.empty() && out.back() == ' ') out.pop_back();
    return out;
}

// --- cgen_com.cpp: COM类工厂 + 接口vtable + RaiseEvent + 事件接收器 ---

// 账 §56.48: 「这个类声明过事件吗」只有**这一份**答案 —— 类工厂体 (出厂写 `me->events = NULL`)
// 与出厂那一腿 (放走事件汇) 共用它, 不各答一遍。
static bool moduleDeclaresEvents(Module& module) {
    for (auto& decl : module.declarations) {
        if (decl && decl->kind == ASTNodeKind::EventDecl) return true;
    }
    return false;
}

void CCodeGen::emitClassFactory(Module& module) {
    std::string clsStruct = "vb6_cls_" + cIdent(moduleName_);  // Fix 013: VB_Name

    c_.emitBlank();
    c_.emitLine("// === 类工厂函数: " + module.moduleName + " ===");
    c_.emitBlank();

    // ai/084c: Class_Initialize 形参 → 带参工厂 _NewParams(实参)。
    // _New(void) 保留为默认值路径 —— 默认实例 (_Default)/COM 打包 (vb6_ComPack_*)/
    // 隐式 As New 等内部自动创建通路仍以零参 _New() 为契约, 不能因带参构造而消失。
    SubDecl* initSub = nullptr;
    for (auto& decl : module.declarations) {
        if (decl->kind == ASTNodeKind::SubDecl) {
            auto& sub = static_cast<SubDecl&>(*decl);
            if (sub.name == "Class_Initialize") { initSub = &sub; break; }
        }
    }
    const bool hasCtorParams = initSub && !initSub->params.empty();
    if (hasCtorParams) {
        for (auto& p : initSub->params) {
            if (!p->isByVal || p->isOptional) {
                diag_.error(DiagnosticID::CodeGenUnsupportedFeature, initSub->loc,
                    "带参构造 (Class_Initialize 带形参) 目前仅支持非 Optional 的 ByVal 参数");
                break;
            }
        }
    }

    // 工厂公共体: 分配 + iface/vtbl 初始化 + 字段默认值 + 事件指针 + Class_Initialize
    auto emitFactoryBody = [&](const std::string& ctorCallSuffix) {
    c_.emitLine(clsStruct + "* me = (" + clsStruct + "*)vb6_Alloc(sizeof(" + clsStruct + "));");
    c_.emitLine("if (!me) return NULL;");
    // ExeComBridge 01: 无条件初始化 (原先仅 DLL). __comObj 现在是所有类模块
    //   结构体的首字段 (见 cgen_base_generate_c_open.inc), EXE 的 _New() 与
    //   DLL 侧保持一致; 纯 EXE 下无人写读, 恒 NULL, 行为零变化.
    c_.emitLine("me->__comObj = NULL;  /* P6.6.3: no COM wrapper yet */");
    // Fix <vbeclipse> rev30: 把本实例登记进 RTL 的「裸工程类实例 → coclass 描述」表。
    //
    // 这张表**今天还没有读者** (账 #305 §B187 读数 B/G, 2026-09/10 两次普查都是 0 枚),
    // 所以下面那段"为什么必须有这一步"写的是一条**还没兑现的前提**, 不是既成事实:
    //   晚绑定调用点传进来的是**裸 `vb6_cls_X*`**, 首字段 `__comObj` 恒 NULL ⇒ 没有
    //   真 vtable ⇒ `vb6_ComIsDispatchable` 判否 ⇒ `vb6_getDispid` 返 DISPID_UNKNOWN
    //   ⇒ `vb6_ComCall` 的返回值永远是 **VT_EMPTY** —— 这一段实测成立;
    //   但"登记之后晚绑定就能答"不成立, 因为没人来查这张表 (实证: `.build/k81_run.bat`
    //   那台 EXE 夹具里 `Set v = o` 发成裸指针赋值、`v.Twice(21)` 至今空答)。
    // 订正一条旧说法: 先前记的"EXE 里没有 CoClass 块 ⇒ `_d` 恒 NULL ⇒ 工程内实例没进表"
    // 是**错的** —— EXE 也链一张完整 coclass 表 (`com_entry.c`, ExeComBridge 01), 收集判据
    // 是类的 Instancing (`cgen_util_dllentry_collect.inc`), 与有没有手写 CoClass 块无关。
    //
    // 2026-10-15 口径 (账 #305 §B187 第二格, 用户拍定): 不给"所有工程内类默认建 COM 元数据",
    // 而是**按工程类型分档** —— 只有 ActiveX 那一档 (`Type=DLL` / `Type=Control`, 后端读
    // `isDll_`, 与 `driver_compile.cpp` 里置位的那两条同一个口径) 才喂这张表; 标准 EXE /
    // OLE Exe 不付这份每实例一格的代价, 于是那条「裸实例 → desc」的读者接上之后也只服务
    // ActiveX 工程。非 ActiveX 撤掉的是**登记腿**, 类结构体首字段 `__comObj` 照旧无条件初始化。
    // 登记放在**工厂**里而不是别处: 每个实例必经此处; 而且 desc 按类模块名查
    // (`vb6_FindCoClassDesc("<模块名>")`), 不需要在类工厂里再存一份 desc。
    // 未进 coclass 表的类 (Instancing 不是 MultiUse/SingleUse、无 Public 成员等) 查不到
    // → 传 NULL → 不登记。
    // b909: 标准 EXE 也登记 —— 晚绑定 DispView 入口 (vb6_ComDispViewIn) 靠这张弱表
    // 把 `As Object` 槽里存的裸工程类实例（如 clsFastCollection.Item(x)）临时包成
    // IDispatch 视图，否则 `Col.Item(x).Height` 全判 notdispatchable 读空。
    // EXE 同样链了完整 coclass 表 (ExeComBridge 01)，查不到 desc 的类仍不登记。
    c_.emitLine("{ const vb6_CoClassDesc* _d = vb6_FindCoClassDesc(\"" + cIdent(module.moduleName) + "\");");
    c_.emitLine("  if (_d) vb6_RegisterProjectClassInstance((void*)me, _d);  /* Fix <vbeclipse> rev30 / b909 */ }");
    emitIfaceNewInit(module);  // tB Interface 契约 (B04): me->__iv_<I>.vt = &vb6_ivtbl_<I>_for_<C>
    emitClassVirtNewInit(module);  // tB Inherits (B08d): me->__cvtbl = &vb6_cvtbl_<本类>_impl

    // 初始化所有字段为默认值
    // 同时注册BSTR/Long类型成员到knownBstrVars_/knownLongVars_ (用于赋值时BSTR安全处理)
    for (VariableDecl* var_p : structFieldDecls(module)) {
        if (var_p) {
            auto& var = *var_p;
            std::string field = cIdent(var.name);
            // 注册到类型集合 (用于后续赋值时BSTR安全处理)
            std::string lower = var.name;
            std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
            if (var.asType) {
                Vb6Type vtype = resolveArrayElemType(var.asType.get());
                if (vtype == Vb6Type::String) knownBstrVars_.insert(lower);
                else if (vtype == Vb6Type::Long || vtype == Vb6Type::Integer || vtype == Vb6Type::Boolean) knownLongVars_.insert(lower);
                else if (vtype == Vb6Type::Double || vtype == Vb6Type::Single) knownDoubleVars_.insert(lower);
            }
            if (var.isDynamicArray) {
                // 动态数组 `Dim x() As T`: ReDim 前不分配 (VB6 语义), NULL 起步
                c_.emitLine("me->" + field + " = NULL;");
            } else if (!var.dimensions.empty()) {
                // 定长数组成员: VB6 **每个实例创建时自动分配** (每个实例一份)。
                // 此前只置 NULL —— 类成员数组从未分配, Class_Initialize 里首次读写
                // (cDlg.cls 的 InitCustomColors) 解引用 NULL SafeArray → AV 读 0xC
                // (Task #44 SSTabEx "..." 按钮 cDlg.ShowColor 实测 0xC0000005)。
                // 模块级 (cgen_decl_var.cpp) / 过程局部 (cgen_localdecl.cpp) 都有
                // 创建逻辑, 唯类实例成员漏了 —— 补齐。Destroy 侧已有 vb6_SA_Destroy
                // (本文件 _Destroy 循环), 生命周期闭环。
                int dimCount44 = (int)var.dimensions.size();
                Vb6Type elemType44 = resolveArrayElemType(var.asType.get());
                std::string saElem44 = mapSaElemType(elemType44);
                std::string udtC44 = resolveArrayUdtElemCType(var.asType.get());
                if (dimCount44 == 1) {
                    auto& dim44 = var.dimensions[0];
                    std::string lb44 = "0", ub44 = "0";
                    if (dim44.lower) { emitExpr(*dim44.lower); lb44 = std::move(lastExpr_); }
                    if (dim44.upper) { emitExpr(*dim44.upper); ub44 = std::move(lastExpr_); }
                    if (!udtC44.empty()) {
                        // UDT 元素: 字段类型 SafeArray1D*, _Udt 版创建 (口径同
                        // cgen_localdecl.cpp:73), 销毁走 vb6_SA_Destroy 通用路径
                        c_.emitLine("me->" + field + " = vb6_SafeArrayReDim1D_Udt((int32_t)sizeof(" + udtC44 + "), " + lb44 + ", " + ub44 + ");");
                    } else {
                        c_.emitLine("me->" + field + " = vb6_SafeArrayCreate1D(" + saElem44 + ", " + lb44 + ", " + ub44 + ");");
                    }
                } else {
                    // 多维: 字段类型 SafeArrayND* (cgen_base_generate_c_open.inc:97)
                    std::string bounds44 = "_cbounds_" + field;
                    c_.emitLine("vb6_SafeArrayBound " + bounds44 + "[] = {");
                    c_.indent();
                    for (int d44 = 0; d44 < dimCount44; d44++) {
                        auto& dim44 = var.dimensions[d44];
                        std::string lb44 = "0", ub44 = "0";
                        if (dim44.lower) { emitExpr(*dim44.lower); lb44 = std::move(lastExpr_); }
                        if (dim44.upper) { emitExpr(*dim44.upper); ub44 = std::move(lastExpr_); }
                        std::string tr44 = (d44 < dimCount44 - 1) ? "," : "";
                        c_.emitLine("{" + lb44 + ", (" + ub44 + " - " + lb44 + " + 1)}" + tr44);
                    }
                    c_.dedent();
                    c_.emitLine("};");
                    if (!udtC44.empty()) {
                        c_.emitLine("me->" + field + " = vb6_SafeArrayReDimND_Udt((int32_t)sizeof(" + udtC44 + "), " + std::to_string(dimCount44) + ", " + bounds44 + ");");
                    } else {
                        c_.emitLine("me->" + field + " = vb6_SafeArrayCreateND(" + saElem44 + ", " + std::to_string(dimCount44) + ", " + bounds44 + ");");
                    }
                }
            } else if (var.asType) {
                Vb6Type fvt = resolveArrayElemType(var.asType.get());
                // Fix 084m: 字段C类型为指针 (void*/vb6_ComIface_X*/vb6_cls_X*/vb6_SafeArray1D*)
                // → 初始化为 NULL。resolveArrayElemType 对外部COM类型(ADODB.Connection等)返回
                // Variant, 若用 vb6_VariantEmpty() 初始化指针字段会 C2440
                // (cDataBase: me->Rs/Conn/pvWhereParams/Cmd = vb6_VariantEmpty())。
                std::string fieldCT = mapTypeRef(var.asType.get());
                if (!fieldCT.empty() && fieldCT.back() == '*') {
                    c_.emitLine("me->" + field + " = NULL;");
                } else if (fvt == Vb6Type::UserDefinedType || cTypeIsValueAggregate(fieldCT)) {
                    // Fix 038: UDT 字段不能用 = 0 初始化 (C2440), 改用 memset 零化
                    // 账 #305 第二百一十五刀: 同一档再认**legacy 接口视图** (`vb6_iface_<I>` =
                    // 值结构体 { vtbl, obj }) —— 它不带星号 ⇒ 过不了上面那道指针闸，落到下面
                    // `defaultValue(Object)` 交出的 NULL ⇒ cl C2440 (探针 .local/probe_legfield
                    // 实测 = 类工厂里 `me->m_lv = NULL;`)。问句不新立: 值聚合那一档的主人是
                    // 第一百八十八刀那位 `cTypeIsValueAggregate` (UDT ∪ vb6_iface_)。
                    // 账 #305 第二百一十七刀: 零化那一发本身也不再由站点拼 —— 交回值结构体空形那
                    // 一位主人 (与 Set 置空那一站同一个形状)，站点只留「这一档要不要零化」那一问。
                    emitValueStructSlotClear("me->" + field);
                } else {
                    c_.emitLine("me->" + field + " = " + defaultValue(fvt) + ";");
                }
            } else {
                // Fix 089j: VB6 无 As 类型声明的成员变量默认 Variant (C 字段
                // 类型 vb6_VARIANT), 不能 `= 0` 初始化 → C2440 (int→vb6_VARIANT),
                // 必须用 vb6_VariantEmpty() (与显式 `As Variant` 的 Tag 字段一致).
                c_.emitLine("me->" + field + " = vb6_VariantEmpty();");
            }
        }
    }

    // P6.5: 初始化事件接收器指针为NULL
    bool hasEvents = moduleDeclaresEvents(module);
    if (hasEvents) {
        c_.emitLine("me->events = NULL;  /* P6.5: no event sink initially */");
        c_.emitLine("me->eventsOwned = NULL;  /* 账 §56.48: 归本实例所有那枚汇 (堆上) */");
    }

    // tB Inherits (B09): 祖先的 Class_Initialize **先**跑 (链上根→叶), 再跑自家那份。
    // 自家没有 Class_Initialize 时也要跑祖先的 —— 所以这条在下面的 initSub 判空之外。
    emitClassInitChain(module);

    // 084c: 自家 Class_Initialize —— 访问级别命名 + 带参构造 (_NewParams) 时透传实参
    if (initSub) {
        c_.emitLine(cProcName("Class_Initialize", initSub->access, isClassModule_ ? moduleName_ : "")
                    + "(me" + ctorCallSuffix + ");");
    }
    c_.emitLine("return me;");
};

    if (hasCtorParams) {
        // _New(void): 各形参默认值兜底 (内部自动创建路径产出"默认初始化"实例)
        c_.emitLine(clsStruct + "* " + clsStruct + "_New(void) {");
        c_.indent();
        std::string defaults;
        for (auto& p : initSub->params) {
            if (!defaults.empty()) defaults += ", ";
            Vb6Type pt = p->asType ? resolveArrayElemType(p->asType.get()) : Vb6Type::Variant;
            defaults += defaultValue(pt);
        }
        c_.emitLine("return " + clsStruct + "_NewParams(" + defaults + ");");
        c_.dedent();
        c_.emitLine("}");
        c_.emitBlank();
        // _NewParams: 真工厂, 形参映射与类方法 (makeParamList) 完全一致
        c_.emitLine(clsStruct + "* " + clsStruct + "_NewParams(" + makeParamList(initSub->params) + ") {");
        c_.indent();
        std::string argNames;
        for (auto& p : initSub->params) {
            if (!argNames.empty()) argNames += ", ";
            argNames += cIdent(p->name);
        }
        emitFactoryBody(", " + argNames);
        c_.dedent();
        c_.emitLine("}");
    } else {
        c_.emitLine(clsStruct + "* " + clsStruct + "_New(void) {");
        c_.indent();
        emitFactoryBody("");
        c_.dedent();
        c_.emitLine("}");
    }

    // _Destroy: 终止+释放
    // 账 #305 §B188 (第九十刀): terminate 那一步跑在自带帧里(`vb6_RunVbProtected`), 抛出来的号
    // 先接住, 等下面那三截尾巴(字段 BSTR / 数组字段 / vb6_Free(me))走完再交回外层帧。以前的做法
    // 是把整趟 destroyFunc 包进 ComObj_Release 的帧里(第八十刀), 那一趟 longjmp 会连尾巴一起跳掉:
    // 实测每枚抛错的出厂漏一份实例资源(x64 约 35 字节、x86 约 17 字节, 带一枚 String 字段约 120,
    // 出厂干净那枚恒 0; 尺 .build/k107_leak_probe.c / 读数 .build/k108_*.txt .build/k109_x64.txt)。
    // 出厂两腿都汇到 `_Destroy` 这一处(`instanceClaimRelease` 的末尾就直接调它), 所以边界装在这里
    // 是一份答案; 装在两条腿上就是两份。
    std::string destroyTermCall;
    for (auto& decl : module.declarations) {
        if (decl->kind == ASTNodeKind::SubDecl) {
            auto& sub = static_cast<SubDecl&>(*decl);
            if (sub.name == "Class_Terminate") {
                destroyTermCall = cProcName("Class_Terminate", sub.access,
                                            isClassModule_ ? moduleName_ : "");
                break;
            }
        }
    }
    const bool destroyHasTerm = !destroyTermCall.empty();
    c_.emitBlank();
    c_.emitLine("void " + clsStruct + "_Destroy(" + clsStruct + "* me) {");
    c_.indent();
    if (destroyHasTerm) {
        // 声明必须在 `if (!me) return;` 之前: 生成的 C 要按 C89 的"块首声明"排
        c_.emitLine("int32_t vb6_termErr = 0;  /* 账 305 B188: terminate 抛出来的号 */");
    }
    c_.emitLine("if (!me) return;");

    if (destroyHasTerm) {
        c_.emitLine("vb6_termErr = vb6_RunVbProtected((void(*)(void*))" + destroyTermCall +
                    ", me);  /* 账 305 B188: 体抛错也要把下面的尾巴走完 */");
    }

    // 字段出厂: 「是不是数组」必须问在元素档之前 —— 账 #305 §B220 (第二百二十二刀)。
    // resolveArrayElemType 把数组性剥掉, 所以先问元素档的那一版里 `Dim m_Keys() As String`
    // 答出 String, 走进标量那一支把 SafeArray 载体整枚交给 SysFreeString = 堆损坏
    // (靶工程 List/PopupMenu 释放那一趟打死客户端, 读数见 ai/022 第二百二十一刀)。
    for (VariableDecl* var_p : structFieldDecls(module)) {
        if (var_p) {
            auto& var = *var_p;
            Vb6Type varType = var.asType ? resolveArrayElemType(var.asType.get()) : Vb6Type::Variant;
            if (var.isDynamicArray || !var.dimensions.empty()) {
                // 账 #305 §B218 (甲) 腿⑤ 数组档 (第一百四十刀): 元素那一枚引用由**那一格元素**握,
                // 而载体销毁那一发认不出工程类裸结构体 (`vb6_ReleaseObject` 的 Fix 191 判据) ⇒
                // 每枚被数组字段持有的实例永不走 Class_Terminate (漏, 不是崩)。逐元素放手交回
                // RTL 那一趟 (release 是函数指针: 谁的出口只有调用方知道), 且必须排在销毁载体之前。
                // 元素档 = 与下面标量那一支同一个问句; 多维载体不是 vb6_SafeArray1D ⇒ 维持"不动"
                // (真语料里工程类数组字段全是 1 维, 尺 .build/k1477_decl140.py)。
                const std::string elemStruct = var.asType
                    ? projectClsStructOfCType(mapTypeRef(var.asType.get())) : std::string();
                if (!elemStruct.empty() && var.dimensions.size() <= 1) {
                    c_.emitLine("vb6_SA_ReleaseElements(me->" + cIdent(var.name) + ", " + elemStruct +
                                "_Release);  /* 账 #305 (甲) 腿⑤ 数组档: 元素出厂逐枚交回 */");
                }
                c_.emitLine("if (me->" + cIdent(var.name) + ") vb6_SA_Destroy(me->" + cIdent(var.name) + ");");
            } else if (varType == Vb6Type::String) {
                // 标量 String 字段: 这一格自己就是那枚 BSTR
                c_.emitLine("vb6_BSTR_Free(me->" + cIdent(var.name) + ");");
            } else if (var.asType) {
                // 账 #305 §B218 (甲) 腿⑤: 字段那一枚引用**由字段自己握** —— 覆写(腿②)与置空(腿③)
                // 两站从第一刀起就问同一位主人, 只有出厂这一站缺着: 持有者拆掉时字段里那枚没人退,
                // 于是每枚被字段持有的实例永不走 Class_Terminate (漏, 不是崩)。
                // 类名问 `mapTypeRef` = 发这枚字段那一行用的同一个答案, 不开第二问;
                // 答出来不是 `vb6_cls_X*` 那一个形状 (As Object 是 void* / As Variant 是槽 /
                // 外部接口是裸指针) 就维持今天的"不动"。
                const std::string fieldCT = mapTypeRef(var.asType.get());
                const std::string fieldStruct = projectClsStructOfCType(fieldCT);
                if (!fieldStruct.empty()) {
                    c_.emitLine("if (me->" + cIdent(var.name) + ") " + fieldStruct +
                                "_Release(me->" + cIdent(var.name) +
                                ");  /* 账 #305 (甲) 腿⑤: 字段那一枚引用出厂放手 */");
                } else if (var.asType->kind == ASTNodeKind::SimpleTypeRef &&
                           isObjectTypeName(static_cast<SimpleTypeRef*>(var.asType.get())->name)) {
                    // 账 #305 §11.133 (第一百五十二刀): `As Object` 字段。腿②(覆写)与腿③(置空)
                    // 从第一刀起就是 `vb6_ReleaseObject(&字段)` (见下面 Set 访问体那一格), 只有
                    // 出厂这一站缺着 —— 字段里那一枚没人退, 被它持有的实例永不走
                    // `Class_Terminate` (漏, 不是崩)。
                    // 闸只那一把字面量 `Object`: `As <工程接口>` / `As Collection` 也落在同一个
                    // C 形 `void*` 里, 但它们不是本刀的靶 —— 接口视图那一枚从来没 AddRef 过,
                    // 出厂 Release 就是越权 (k175 的 `m_lv` 正是那一格)。裸实例那一路由
                    // `vb6_ReleaseObject` 自己的 Fix 191 判据拦下 (非可分派只清指针)。
                    c_.emitLine("vb6_ReleaseObject((void**)&me->" + cIdent(var.name) +
                                ");  /* 账 #305 §11.133: As Object 字段出厂放手 */");
                } else if (varType == Vb6Type::Variant) {
                    // 账 #305 §11.134 (第一百五十三刀): `Private mV As Variant` 那一档。
                    // 槽里那一枚 (VT_DISPATCH 的实例引用 / BSTR / 数组) 归槽自己握 (写口
                    // 走 `vb6_VariantAssign` = Clear + 深拷贝, 已在同一条路上取过引用),
                    // 出厂这一站以前整支不出现 ⇒ 槽里那一枚没人退 (漏), 且持有者拆掉之后
                    // 槽的内存随 `vb6_Free(me)` 一起消失, 那一枚就彻底丢了。
                    // `vb6_VariantClear` 就是与写口成对的那一半: 对空槽是空转。
                    //
                    // 但 resolveArrayElemType 对符号表查不到的外部 COM 对象类型
                    // (如 MyComboBox 的 `Private mFont As Font`) 也回落 Variant，
                    // 而字段 C 形态由 mapTypeRef 发成 `void*`（写口按 COM 引用计数
                    // AddRef/Release）。把对象指针当 vb6_VARIANT 清槽会读对象内存当
                    // vt/parray ⇒ 关闭 UC 时随 ASLR 偶发读野指针崩溃（0xC000041D）。
                    // 按字段 C 形态分流：`void*` 走对象放手，真 Variant 槽才清槽。
                    if (fieldCT == "void*") {
                        c_.emitLine("vb6_ReleaseObject((void**)&me->" + cIdent(var.name) +
                                    ");  /* 外部 COM 对象字段出厂放手 */");
                    } else {
                        c_.emitLine("vb6_VariantClear(&me->" + cIdent(var.name) +
                                    ");  /* 账 #305 §11.134: Variant 字段出厂清槽 */");
                    }
                }
            }
        }
    }

    // 账 §56.48: **归本实例所有**的那枚汇 (类成员 WithEvents 那一路, 堆上) 出厂时放手。
    // 放的是 `eventsOwned` 而不是 `events` —— UC (.ctl) 那一路把 `events` 指向**函数内
    // static 汇** (别人的内存), 对它 vb6_Free 就是 free 掉一块静态 ⇒ 实测 0xC0000374 堆损坏。
    // `eventsOwned` 只有类成员那一路会写 ⇒ 放手的对象唯一。
    if (moduleDeclaresEvents(module)) {
        c_.emitLine("if (me->eventsOwned) { vb6_Free(me->eventsOwned); me->eventsOwned = NULL; }  /* 账 §56.48: 事件汇出厂放手 */");
    }

    // 账 #481 = 第一百八十二刀: 登记腿的配对另一半 —— 表是「裸实例 → desc」的弱映射,
    // 登记了就必须在实例真被拆掉之前撤下来。否则地址留在表里 (地址复用后按旧指针查会答旧类),
    // 且登记计数只增不减 ⇒ 累计建过 VB6_PROJCLASS_MAX 枚实例之后新实例一个都登记不进去。
    // 闸与登记腿同一道 isDll_ (非 ActiveX 从来没喂过那张表, 也就不发这一行 ⇒ 产物零移动)。
    c_.emitLine("vb6_UnregisterProjectClassInstance((void*)me);  /* (b) 档注销腿: 与登记同一道闸 / b909 */");
    c_.emitLine("vb6_Free(me);");
    if (destroyHasTerm) {
        // 尾巴拆完了, 号才交出去: COM 出厂那一腿由 ComObj_Release 的帧接住(照旧记一条带号诊断),
        // 进程内的 `Set x = Nothing` 那一腿由调用方自己的 On Error 接住 —— 两条都跟改前同形,
        // 区别只在实例这回真被拆掉了。
        c_.emitLine("if (vb6_termErr) vb6_RaiseError(vb6_termErr, vb6_ErrDescription());  /* 账 305 B188: 号在尾巴之后交回外层帧 */");
    }
    c_.dedent();
    c_.emitLine("}");

    // 账 #305 §B218 (甲, 第一刀) = 引用计数那一问的**唯一一位主人**: 每个类模块一对出入口,
    // 发在本类自己的 .c 里 (结构体完整类型可见), 声明在 .h (跨模块的槽要调它)。
    // 为什么是一对导出函数而不是每条腿各写三行: 这条判断有四个分支 (空实例 / 还有引用 /
    // 被 __comObj 接走 / 真该拆), 五腿各 inline 一遍 = 五位主人 (#167/#231/#245/#298/#443 那一族)
    // —— 今天那三处手抄 (接口 AddRef / Release / claim 桩) 就在这一刀改成转调它。
    c_.emitBlank();
    c_.emitLine("unsigned long " + clsStruct + "_AddRef(void* instance) {");
    c_.indent();
    c_.emitLine(clsStruct + "* me = (" + clsStruct + "*)instance;");
    c_.emitLine("if (!me) return 0UL;");
    c_.emitLine("me->__refcount += 1;");
    c_.emitLine("return (unsigned long)me->__refcount;");
    c_.dedent();
    c_.emitLine("}");
    c_.emitBlank();
    c_.emitLine("unsigned long " + clsStruct + "_Release(void* instance) {");
    c_.indent();
    c_.emitLine(clsStruct + "* me = (" + clsStruct + "*)instance;");
    c_.emitLine("if (!me) return 0UL;");
    c_.emitLine("me->__refcount -= 1;");
    c_.emitLine("if (me->__refcount > 0) return (unsigned long)me->__refcount;  /* 还有人握 */");
    // 实例已被 COM 包装器接管时 (__comObj 非空) 销毁权在包装器 (P6/B13 统一两套计数)
    c_.emitLine("if (me->__comObj != NULL) return 0UL;  /* wrapper owns teardown */");
    c_.emitLine(clsStruct + "_Destroy(me);  /* 0 引用: Class_Terminate + 释放 */");
    c_.emitLine("return 0UL;");
    c_.dedent();
    c_.emitLine("}");

    // ExeComBridge 03: COM 实参打包函数 (每个类模块一个).
    //   `New <本工程类>` 出现在 COM 调用实参位置时 (cgen_util_com.cpp comPackExpr),
    //   通用打包 vb6_ComPackValue 会把裸 vb6_cls_X* 当 VT_DISPATCH 传出去, 对端
    //   AddRef 时把结构体首字段当 vtable → 0xC0000005
    //   (VBMAN_DEMO: .Router.Reg "Demo", New bHello).
    //   本函数先经 __comObj 包装成真 IDispatch 再转 VARIANT (RTL:
    //   vb6_ComPackVB6InstanceRaw). 类名用原始名 —— desc 表的 classVariable 即
    //   VB_Name (cgen_util_dllentry_collect.inc), 查找按 _stricmp 大小写不敏感.
    c_.emitBlank();
    c_.emitLine("// ExeComBridge 03: 工程类实例 → COM 实参 (先包装成 IDispatch 再转 VARIANT)");
    c_.emitLine("void* vb6_ComPack_" + cIdent(moduleName_) + "(void* instance) {");
    c_.indent();
    c_.emitLine("return vb6_ComPackVB6InstanceRaw(\"" + moduleName_ + "\", instance);");
    c_.dedent();
    c_.emitLine("}");
}

// 账 #305 §B218 (甲) 腿②③: 「覆写 / 置空一枚 typed 工程类槽」收成一位主人。
// 为什么是一条函数而不是站点各写三行: 「这一格该不该放手」的判断跟着上面那对出入口走,
// 站点抄一遍就多一位主人 (#167/#231/#245/#298/#443 那一族)。valueExpr 传空串 = 置空。
// 顺序 = **先 claim 新、再 release 旧** —— 接口那族 emitIvrefQiSet 撞过的同一件事:
// 先放旧会让 `Set a = a` 在自己还没换掉之前把自己拆掉。
// rhsTransferred = 右侧那枚引用**已经带着对价交给这一格了**: 两种成因 (`New <类>` 与工程内过程
// 的调用, 见 rhsTransfersProjectRef) ⇒ 移交、不 claim。
// <ucSlider 双击崩溃>: 右值是**设计期放在窗体上的工程内 UserControl** 时, 它在生成 C 里
// 没有同名实例变量, 只有宿主句柄槽 (`vb6_hwnd_<名>`) 或控件数组元素
// (`vb6_CtrlArr_GetAt(&vb6_arr_<名>, idx)`)。这两种形态交回的都是 HWND, 而
// vb6_ComObject_UnboxVb6Instance 对 HWND 是「原样交回」⇒ 下游 `vb6_cls_X_AddRef(HWND)`
// 把窗口内存当引用计数写 = 0xC0000005 (ucSliderDemo 双击后鼠标移入控件即崩, 见 handoff)。
// 按控件注册表 (knownUserControlCtrlVars_ = 控件名 → .ctl 自己的 VB_Name) 认名字, 认出来
// 才换成 `vb6_UC_InstanceOf(句柄)` —— 与 ucInstanceThisPtrExpr 同一口径。
static bool isUcCtrlHwndExprForClass(
        const std::string& valueExpr, const std::string& className,
        const std::unordered_map<std::string, std::string>& ucCtrlVars) {
    if (valueExpr.empty() || ucCtrlVars.empty()) return false;
    std::string core = valueExpr;
    const size_t cm = core.find("  /*");
    if (cm != std::string::npos) core = core.substr(0, cm);
    const std::string hwndPfx = "vb6_hwnd_";
    const std::string arrPfx = "vb6_CtrlArr_GetAt(&vb6_arr_";
    std::string ctrlName;
    if (core.compare(0, hwndPfx.size(), hwndPfx) == 0) {
        ctrlName = core.substr(hwndPfx.size());
    } else if (core.compare(0, arrPfx.size(), arrPfx) == 0) {
        const size_t e = core.find_first_of(",)", arrPfx.size());
        if (e == std::string::npos) return false;
        ctrlName = core.substr(arrPfx.size(), e - arrPfx.size());
    } else {
        return false;
    }
    auto it = ucCtrlVars.find(Symbol::toLower(ctrlName));
    if (it == ucCtrlVars.end()) return false;
    return className.empty() || Symbol::toLower(it->second) == Symbol::toLower(className);
}

void CCodeGen::emitClassSlotRefSet(const std::string& target, const std::string& className,
                                   const std::string& valueExpr, bool rhsTransferred, bool outSlot,
                                   const std::string& slotElemType) {
    const std::string clsStruct = "vb6_cls_" + cIdent(className);
    // 账 <ucTreeView 展开链>: 「class 槽收的是实例还是包装器」只在**这一位主人**里答。
    // COM 交回来的工程类对象是 `vb6_ComObject` **包装器** (vb6_ComCallObject /
    // vb6_ComGetObjectProp / Collection.Item 都交这一枚), 而 `vb6_cls_X*` 槽按字段读 ——
    // 包装器当实例用 = 把它的 vtable 当第一个字段读。实测 tests/ucTreeView Form2:
    //   `Set N = N.Childs(i)` 发成裸 `N = vb6_ComCallObject(...)` ⇒ 随后 `N.Childs.Count`
    //   读成 0 (包装器 x86 偏移 12 才是实例), 三级路径一次都不往下走;
    //   `Set x = r.Childs(1)` 后 `x.Text` 读出 0x44004300 一类的垃圾, Len() = 1140851328,
    //   过程出口 `vb6_cls_Node_Release(包装器)` 直接 0xC0000374 (heap corruption)。
    // 实参那一站早就做了这件事 (cgen_expr_call_arg_emit.inc 的 腿⑤ IsBoxed 块), 槽这一站
    // 一直漏着 —— 两处同一问句, 这里不再手抄 IsBoxed/GetInstance 两行: UnboxVb6Instance
    // 自带 IsWindow/可读/vtable 身份三闸, 不是包装器的值 (裸实例 / 外部 IDispatch / HWND)
    // 原样交回, 所以对 `New`、裸类变量、rhsTransferred 各档都无害。
    // 唯一的例外是**工程内 UserControl 的宿主句柄** (见下面 isUcCtrlHwndExprForClass):
    // 它既不是包装器也不是实例, 必须先把句柄反查成实例再进 AddRef。
    const bool ucHwndRhs = isUcCtrlHwndExprForClass(valueExpr, className,
                                                   knownUserControlCtrlVars_);
    auto slotValue = [&](const std::string& t) -> std::string {
        if (ucHwndRhs) {
            return "(" + t + ")vb6_ComObject_UnboxVb6Instance((void*)((" + clsStruct
                 + "*)vb6_UC_InstanceOf(" + valueExpr + ")))";
        }
        return "(" + t + ")vb6_ComObject_UnboxVb6Instance((void*)(" + valueExpr + "))";
    };
    if (outSlot) {
        // 腿②' = 写进一枚**活在本过程之外**的槽 (ByRef 出参那座桥的写回站)。这里的判断只有一条
        // 加法: 取走一枚引用。**不退旧值** —— 那种槽今天整个在计数系统外面, 退它 = 多退一次;
        // 「出参写回该不该放手旧值」与下标槽是同一格, 在册等腿⑤ 一起答。
        // 腿②': Set 出参槽
        c_.emitLine("{  /* 账 #305 (甲) 腿②': Set 出参槽 " + commentStripBlockComments(target) + " */");
        c_.indent();
        c_.emitLine(target + " = " + slotValue("void*") + ";");
        if (!rhsTransferred) {
            c_.emitLine("if (" + target + ") " + clsStruct + "_AddRef(" + target + ");");
        }
        c_.dedent();
        c_.emitLine("}");
        return;
    }
    const std::string legTag = valueExpr.empty() ? "③" : "②";
    const std::string oldSlot = "__clsold" + std::to_string(ivrefSetSeq_++);
    if (!slotElemType.empty()) {
        // 第一百三十九刀量完的形状: 目标是一枚**数组元素** (类数组的元素档是 void*) ⇒ 先把
        // 地址落一枚临时量，之后读、写、claim、退旧全部走这一枚 —— 「下标算术算几次」这一问
        // 于是只有一个答案 (一次)。抄 target 三遍那一形 (下面那条直写臂) 用在这里就是把 1 次
        // 悄悄改成 3 次：本机 VB-family 运行期对 `a(Bump())` 与 `a(Bump()+k-1)` 两形都答 1。
        const std::string addrSlot = "__clsaddr" + std::to_string(ivrefSetSeq_++);
        const std::string deref = "(*" + addrSlot + ")";
        // 目标可以是 `VB6_SA_AT(<UDT>, arr, i)` **本身** (纯元素槽), 也可以是它后面挂一枚类字段
        // (`…(i).Field`)。后一形里 classArraySlotElemType 只读得到宏的第一个实参 = **元素**档
        // (整枚 UDT struct), 不是这一格的 C 档 —— 拿它落地址临时量, deref 出来就是整枚 struct:
        // 实测 pdGIF `Set m_allFrames(i).frameDIB = …` 发成 `vb6_type_PD_GifFrame __clsoldN = …;
        // if (__clsoldN) vb6_cls_pdDIB_Release(__clsoldN);` ⇒ cl C2083 + C2172 (+ C2440)。
        // 这一格按类主人自己的 C 档 (`vb6_cls_<类>*`) 落, 元素档 `void*` / `vb6_cls_X*` 原样保留。
        const bool elemIsUdtStruct = slotElemType.compare(0, 9, "vb6_type_") == 0;
        const std::string addrTy = elemIsUdtStruct ? clsStruct + "*" : slotElemType;
        c_.emitLine("{  /* 账 #305 (甲) 腿" + legTag + ": Set 数组元素 " + commentStripBlockComments(target)
                    + " (地址落一次, 下标算术只算一次) */");
        c_.indent();
        c_.emitLine(addrTy + "* " + addrSlot + " = &(" + target + ");");
        c_.emitLine(addrTy + " " + oldSlot + " = " + deref + ";");
        if (!valueExpr.empty()) {
            c_.emitLine(deref + " = " + slotValue(addrTy) + ";");
            if (!rhsTransferred) {
                c_.emitLine("if (" + deref + ") " + clsStruct + "_AddRef(" + deref + ");");
            }
        } else {
            c_.emitLine(deref + " = NULL;  /* Set Nothing (项目类实例) */");
        }
        c_.emitLine("if (" + oldSlot + ") " + clsStruct + "_Release(" + oldSlot + ");");
        c_.dedent();
        c_.emitLine("}");
        return;
    }
    c_.emitLine("{  /* 账 #305 (甲) 腿" + legTag + ": Set " + commentStripBlockComments(target) + " */");
    c_.indent();
    c_.emitLine(clsStruct + "* " + oldSlot + " = " + target + ";");
    if (!valueExpr.empty()) {
        c_.emitLine(target + " = " + slotValue(clsStruct + "*") + ";");
        if (!rhsTransferred) {
            c_.emitLine("if (" + target + ") " + clsStruct + "_AddRef(" + target + ");");
        }
    } else {
        c_.emitLine(target + " = NULL;  /* Set Nothing (项目类实例) */");
    }
    c_.emitLine("if (" + oldSlot + ") " + clsStruct + "_Release(" + oldSlot + ");");
    c_.dedent();
    c_.emitLine("}");
}

// 账 #305 §B218 第三百十四刀: 「这格 C 存储是不是一枚指针形对象槽」的唯一问句。原文是第二百七十一刀
// 长在 cgen_expr_call_com_bind.inc 站点里的 lambda; 本刀第二位读者 (泛对象返回槽的主人) 问的是同一句,
// 于是提到成员位 —— 一处定义, 两处问, 不再手抄第三份。
bool CCodeGen::ctypeIsObjectSlotPtr(const std::string& t) const {
    if (t.empty() || t.back() != '*') return false;
    return t == "void*"                              // As Object
        || t.rfind("vb6_cls_", 0) == 0               // 工程类实例指针
        || t.rfind("vb6_ComIface_", 0) == 0;         // 前期绑定接口指针 (IFont/StdFont)
}

// 账 #305 §B218 (甲) 腿②″: 泛对象槽 (void* 档) 的覆写主人 —— 与 vb6_ReleaseObject (`Set x = Nothing`
// 那一站, 早就在放这一格) **成对**: 一头只退不取, 另一头只取不退, 两半合起来才是 VB 的 `Set a = b`。
// claim 走 vb6_ComAddRefDispatch 而不是裸 AddRef: 它内含 vb6_ComIsDispatchable 那道闸, 对裸工程类实例
// (`vb6_cls_X*`, 首格是 __comObj 而非 vtable) 与 HWND 一律判否 ⇒ 与退那一头同一个安全口径, 不会新造野调用。
void CCodeGen::emitLateSlotRefClaim(const std::string& target, const std::string& valueExpr) {
    // ucSegmentedControl.ctl: `Public Property Get Object() As Object: Set Object = UserControl.Extender`.
    // `UserControl.Extender` 的 C 实体是结构体单例 vb6_UserControl_Extender（裸 `Extender`
    // 那条路已经按 Fix 221 取地址），直接赋给 void* 槽是 C2440。这里补同一条口径：
    // 这枚单例的**地址**就是 Extender 伪对象身份（vb6_UC_IsExtender 只认它）。
    std::string claimed = (valueExpr == "vb6_UserControl_Extender")
        ? "(&vb6_UserControl_Extender)" : valueExpr;
    c_.emitLine("{  /* 账 #305 (甲) 腿②″: Set 泛对象槽 " + target + " */");
    c_.indent();
    c_.emitLine(target + " = " + claimed + ";");
    c_.emitLine("vb6_ComAddRefDispatch((void*)" + target + ");");
    c_.dedent();
    c_.emitLine("}");
}

// 账 #305 §B218 (甲) 腿②″ 的第二问: 「右值那一格是不是**本过程的局部**」。
// VB 里 `Set ret = 局部` 也是取走一枚 —— 但紧接着**过程出口把那枚局部放手**, 一进一出相抵。
// C3 的局部对象格从没进计数系统 (既不 claim 也不在出口 Release, = §B164 那族泄漏账的同一格),
// 所以那一枚引用今天就是**靠裸拷贝交出去**的: 实测 `Common.bas PictureFromHandle`:
//     Dim NewPicture As IPicture                  ' OleCreatePictureIndirect 给它 1 枚
//     Set PictureFromHandle = NewPicture          ' VB: +1, 出口 Release 局部 -1 ⇒ 交出去 1
// 若在这一格也 claim ⇒ 每次调用净 +1, 那一枚永不有人退 (本机实测: 状态条那一路每点一次留一只活 IPicture)。
// 反过来, **模块级槽 / me-> 字段**是计数系统自己会放手的 (源码里明写的 `Set x = Nothing`、
// 字段出厂 腿⑤) ⇒ 不 claim 就变成把别人还要用的那一枚交出去 (= ImageList.ctl:562 那发 AV)。
// 判据 = AST 认标识符 + 发码文本认「裸名」+ knownLocalVars_ (每过程开头清一次的那张表, 与形参同生命周期)。
bool CCodeGen::localSlotHandsOverRef(const std::string& rhsText, const ASTNode* rhs) const {
    if (!rhs || rhs->kind != ASTNodeKind::IdentifierExpr) return false;
    if (rhsText.empty()) return false;
    if (rhsText.find_first_of("(.-[") != std::string::npos) return false;   // 成员 / 下标 / 调用形态不算
    if (!std::isalpha(static_cast<unsigned char>(rhsText[0]))
        && rhsText[0] != '_') return false;
    std::string lower = rhsText;
    std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
    return knownLocalVars_.count(lower) > 0;
}

// 账 #305 §B218 (甲) 刀3: 「这一发右值是不是自带一枚移交过来的引用」—— 上面那位主人「不 claim」
// 那条臂的第二个成因, 与 `New` 同一条契约, 所以只在这一处问, 不在站点各抄一遍。
// 契约的实物 (三台工程同形, 尺 `.build/k1081_proj_emit.c`): 被调方 `Set <返回槽> = <局部/字段>`
// 走 腿② 取走一枚, 出口 腿④ 退的是它自己那枚**局部**, 而返回槽自带那道夹不放手 ⇒ 交出来的指针
// 本身带一枚对价引用; 调用方再 claim 就是每调用净 +1, 那一枚永远没人退 (实测 W6 / W9 `terms=0`)。
// 刻意只认**裸标识符 callee** 且模块符号表认到 Function / Property Get、返回类型是工程 Class:
// 带接收者的成员调用 (`obj.Method()`) 走的是另一套契约 (COM 打包 / 视图 QI), 本刀不碰。
bool CCodeGen::rhsTransfersProjectRef(const ASTNode& expr, bool forViewSlot) {
    // 账 #305 §B218 (甲) 刀3 + 刀4: 「这一发右值自带一枚移交过来的引用」= 上面那位主人
    // 「不 claim」那条臂的**唯一**问句, 三条臂都收在这里 (别处再答一遍 = 第二套判据):
    //   形① `Set c = MakeOne()`               callee 是裸标识符 (刀3);
    //   形② `Set rb = d.RefOf()`              callee 是成员访问 (刀4);
    //   形③ `Set p = Peer` / `Set p = MyBase.Peer`  **无括号**的属性读 = 语义上就是一次调用 (刀4)。
    // 前提在三台工程上逐行核过 (尺 `.build/k1115_membercensus.py` + cls_inh 的 `--emit-c`):
    // 被调方在**自己的返回槽**那一格 claim 一枚, 出口 腿④ 退的是那枚局部、返回槽自带那道夹不放手,
    // 继承那几档包装器 `return vb6_<Base>_M((vb6_cls_<Base>*)me);` 原样转交不退 ⇒ 交出来的指针
    // 本身就带对价 ⇒ 调用方再 claim = 每调用净 +1 = 永不销毁。
    // 反面 = 数据字段: 那一枚仍由持有者握着, 接手会少一枚, 所以字段那一档继续 claim。
    // 第一百三十四刀: 同一位主人多答一档。forViewSlot = 本站槽装的是**接口视图** —— 交出来的
    // 那枚薄指针带的也是对价 (`Set vb6_ret_F = New CB448` 那一档 isNewExpr **不 AddRef** = New 的
    // 初始引用就地移交, 而返回槽在 腿④ 不退)，视图腿② 因此 QI 完必须交回它 (见 emitIvrefQiSet)；
    // 两档互斥, 各站只认自己那一档, 工程类那一站的答案与发码一字不改。
    const ASTNode* callee = nullptr;
    if (expr.kind == ASTNodeKind::IndexOrCallExpr) {
        callee = static_cast<const IndexOrCallExpr&>(expr).callee.get();
    } else if (expr.kind == ASTNodeKind::MemberAccessExpr) {
        callee = &expr;  // 形③: 整枚右值就是一次属性读
    }
    if (!callee) return false;

    if (callee->kind == ASTNodeKind::IdentifierExpr) {
        // 形① (刀3 那一臂, 一字未动)
        const std::string name = static_cast<const IdentifierExpr&>(*callee).name;
        const Symbol* fn = symTab_.lookupModule(name);
        if (!fn || (fn->kind != SymbolKind::Function && fn->kind != SymbolKind::PropertyGet)
            || fn->variableTypeName.empty()) {
            return false;
        }
        if (forViewSlot) return !ivrefCType(fn->variableTypeName).empty();
        return !projectClassNameOf(fn->variableTypeName).empty();
    }
    if (callee->kind != ASTNodeKind::MemberAccessExpr) return false;
    const auto& ma = static_cast<const MemberAccessExpr&>(*callee);
    if (!ma.object) return false;

    // 接收者那一问只有两条答案: 普通表达式问那一位类型推断主人; `MyBase` 这一形按
    // cgen_expr_member_precheck.inc 那条**按名接管**的事实认 (parser 不动), 基名只问链表
    // 那一张表 (classViewByName), 不现拼第二套。
    std::string recvCls;
    const bool myBaseRecv =
        ma.object->kind == ASTNodeKind::IdentifierExpr
        && Symbol::toLower(static_cast<const IdentifierExpr&>(*ma.object).name) == "mybase";
    if (myBaseRecv) {
        const ClassChainView* self = classViewByName(moduleName_);
        const ClassChainView* base =
            (self && !self->baseKey.empty()) ? classViewByName(self->baseKey) : nullptr;
        if (!base || !base->mod) return false;
        recvCls = base->name;
    } else {
        recvCls = inferClassTypeOfExpr(*ma.object);
    }
    if (recvCls.empty()) return false;

    // 字段那一档不是调用 (这张表就是发那行字段声明用的同一位主人; `COM:` 前缀那几档同样
    // 算字段 —— 它们压根不是 vb6_cls_ 实例)。
    if (classTypedFieldMap_) {
        auto itCls = classTypedFieldMap_->find(recvCls);
        if (itCls != classTypedFieldMap_->end()
            && itCls->second.count(Symbol::toLower(ma.memberName)) != 0) {
            return false;
        }
    }
    // 过程返回类: 只认 Function / PropertyGet 符号, 与形① 同一位主人。返回的是工程内**接口**
    // 那一档 = ProjectView (第一百三十四刀), 工程类那一站 (forViewSlot=false) 仍照第一百三十二刀
    // 的原话不认它 —— 薄指针不是实例, 归接口那一位主人管。
    const std::string retCls = getClassMethodReturnType(recvCls, ma.memberName);
    if (retCls.empty()) return false;
    const bool retIsView = !ivrefCType(retCls).empty();
    return forViewSlot ? retIsView : !retIsView;
}

// 账 #305 §B218 (甲) 腿⑤ 第二格 (第一百三十七刀): 「实参这一站交出去之后欠不欠一次交回」。
// 问句不新立, 只把上面那条契约问句与 `New` 那一形成因合起来答一次; forViewSlot 取的是**形参槽
// 自己**那一档 (各站只认自己那一档 = §B221 那条纪律)。
// 账 #305 第二百零五刀: `New <类>` 那一档视图槽从此也答**移交** —— 交付侧给它的正是包出来的
// 薄指针 `&(<实例>->__iv_<I>)` (第二百零四刀那位主人, nullable=false 那一档), 而 `New` 的初始
// 引用就是这一枚的对面价; 视图档的 copy-in 从本刀起不再早退 (它会 AddRef), 这一问不翻正就是
// 给「自己交出的那一枚」再付一遍 = 每调用净 +1 永不销毁。ByVal 那一站同问同一句, 它的实参在
// 问之前已被 ivfix 那一段铸成视图 (见 cgen_expr_call_arg_emit.inc 的 Fix <vbeclipse> 2026-10-12),
// 所以答案一样成立。
bool CCodeGen::argHandsOverProjectRef(const ASTNode& expr, const std::string& clsPtr) {
    const bool forView = clsPtrIsViewSlot(clsPtr);
    if (expr.kind == ASTNodeKind::NewExpr) return true;
    return rhsTransfersProjectRef(expr, forView);
}

// 同一站的**唯一**发码出口: 站点把实参落进一枚只活到这条语句结束的临时量, 这里登记
// 「调用行之后把那一枚交回」。两档形状各一条 —— 实例档问每类一对的 `vb6_cls_X_Release`
// (与 emitClassSlotRefSet 退旧值那一发同一位主人), 视图档走薄指针自己的 vtable
// (与第一百三十四刀 emitIvrefQiSet 末尾那一发同一形状)。
void CCodeGen::registerClassArgRefHandback(const std::string& clsPtr, const std::string& tmp) {
    std::string releaseCall;
    if (clsPtrIsViewSlot(clsPtr)) {
        releaseCall = tmp + "->vt->Release(" + tmp + ")";
    } else {
        const size_t star = clsPtr.find('*');
        const std::string rel
            = (star != std::string::npos) ? clsPtr.substr(0, star) : clsPtr;
        releaseCall = rel + "_Release(" + tmp + ")";
    }
    c_.addPostLine("if (" + tmp + ") " + releaseCall
                   + ";  /* 账 #305 (甲) 腿⑤: 实参那一站交回 */");
}

// 账 #305 §B218 (甲) 形A (第一百四十四刀): 上面那条交回的另一半 —— **借来的实参先付钱**。
// 出参槽那一格从本刀起按 腿② 的形状写 (claim 新 + **当场退旧**)，所以落进那枚临时量的初值
// 必须是**这一格自己的**一枚引用；实参读来的那一枚 (ByVal 形参 / 泛对象槽 / 数组元素 / 属性读)
// 是借的 ⇒ 在这里补一枚 AddRef, 被调方退的就是我们这一枚, 调用者那一格一个字节都不动。
// 为什么还要问一句「槽里是不是包装器」(运行期 vb6_ComObject_IsBoxed, 与 §B187 第五腿那座桥同一把尺):
// 泛对象槽里躺着的是 `vb6_ComObject` 包装器, 对它跑 `vb6_cls_X_AddRef` = 把包装器当实例拆 = 堆损坏
// (实测 x64 停在 PassLate 之后)。剥回实例再 claim ⇒ 临时量握的是实例, 调用者槽里那枚包装器原样留着。
// 账 #305 第二百零五刀: 视图档从此**不再早退** —— 借来的那一形 (裸类变量 / 视图变量) 也要在这一格
// 先落一枚自有引用, 因为被调方 腿② 那一臂当场退旧 (第一百四十四刀的口径对两档槽同形)。修前它一声
// 不出 ⇒ 交回腿净 −1: 视图变量的实跑读数 `vv=2` 照常打、到过程出口拆槽时报 0xC0000374 = 过退的双自由。
// 形状与 emitIvrefRefSet 那发 AddRef 同一位 (薄指针自带 vt, 不问本类那对 mint 出入口)。
void CCodeGen::registerClassArgRefCopyIn(const std::string& clsPtr, const std::string& tmp) {
    if (clsPtr.empty()) return;
    if (clsPtrIsViewSlot(clsPtr)) {
        c_.addPending("if (" + tmp + ") " + tmp + "->vt->AddRef(" + tmp
            + ");  /* 账 #305 (甲) 腿⑤: 借来的实参在这一格先落一枚自有引用 */");
        return;
    }
    const size_t star = clsPtr.find('*');
    const std::string base = (star != std::string::npos) ? clsPtr.substr(0, star) : clsPtr;
    c_.addPending("{ void* __bx = (void*)" + tmp + "; if (__bx) { if (vb6_ComObject_IsBoxed(__bx))"
        + " { void* __bi = vb6_ComObject_GetInstance(__bx); if (__bi) " + tmp + " = (" + clsPtr
        + ")__bi; } " + base + "_AddRef(" + tmp + "); } }  /* 账 #305 (甲) 腿⑤: 借来的实参在这一格先落一枚自有引用 */");
}

// 账 #305 §B218 (甲) 腿⑤ 第三格 (第一百四十六刀): **销毁载体之前**把元素逐枚交回 —— 与上面那条
// copy-in、与第一百四十刀 `_Destroy` 里那一发「元素出厂」同属腿⑤，只是这一站的形状是「载体整块没了」。
// 问句只许问一处 (`classOfArrayCarrier` = 登记表 + 工程类那一闸 + 形状问句)，站点不许各抄一份名单；
// 认不出 (点链成员数组 / `As Object` / `As Variant` / 外部类) 就一声不出 = 维持今天的裸销毁。
// 出口排在销毁**之前**是硬约束: `vb6_SA_ReleaseElements` 要按载体的元素档步进读槽，而
// `vb6_SafeArrayDestroy1D` / `vb6_EraseArrayVar` 一进去就把 data 与载体 free 了。
// RTL 那一头先清槽再放手 ⇒ 被放手那枚的 Class_Terminate 若回头写这一格，不会退第二遍 (同一枚
// 载体的字段出厂那一档也是这个口径，见 cgen_com.cpp 的 `_Destroy`); 固定数组那一支随后 memset
// 已清空的槽 = 无害。多维 (ND) 载体不是 `vb6_SafeArray1D` ⇒ 本刀不硬塞 cast，等 ND 那一枚兄弟出口。
// note 只改**注释**那一截 (第一百五十二刀): 语句站点那一发后面紧跟销毁, 过程出口那一发刻意不销毁
// (载体级的 free 是另一格机制) —— 两发的读者不一样, 注释各说各那句, 臂与问句仍只有一位主人。
void CCodeGen::emitClassArrayElemHandback(const std::string& carrierExpr, const std::string& arrayName,
                                     const std::string& note) {
    const std::string cls = classOfArrayCarrier(arrayName);
    if (cls.empty() || carrierExpr.empty()) return;
    // 载体形状只在这一处问 (第一百四十九刀): 多维那一档换 ND 兄弟出口 ——
    // 1D 那枚读的是 count/lBound 那一套头部字段, 递给 ND 载体就是步长错位。
    const std::string fn = carrierIsMultidim(arrayName) ? "vb6_SA_ReleaseElementsND"
                                                        : "vb6_SA_ReleaseElements";
    c_.emitLine(fn + "(" + carrierExpr + ", " + cls
        + "_Release);  /* 账 #305 (甲) 腿⑤ 数组档: " + note + " */");
}

// P6.4+: 类模块默认实例 (VB_PredeclaredId=True) 惰性单例访问器.
// VB6 为 PredeclaredId 类生成隐藏的全局默认实例, frm 里裸类名成员访问经过
// knownClassVars_ 解析, 对象表达式生成 vb6_cls_X_Default() 调用. 这里生成:
//   static vb6_cls_cTT* g_p_vb6_cls_cTT_Default = NULL;
//   vb6_cls_cTT* vb6_cls_cTT_Default(void) { ... _New() on demand ... }
void CCodeGen::emitClassDefaultInstance(Module& module) {
    if (defaultInstanceClassName(moduleName_).empty()) return;
    std::string clsStruct = "vb6_cls_" + cIdent(moduleName_);
    c_.emitBlank();
    c_.emitLine("// 默认实例 (VB_PredeclaredId=True): 惰性创建共享单例");
    c_.emitLine("static " + clsStruct + "* g_p_" + clsStruct + "_Default = NULL;");
    c_.emitLine(clsStruct + "* " + clsStruct + "_Default(void) {");
    c_.indent();
    c_.emitLine("if (!g_p_" + clsStruct + "_Default)");
    c_.emitLine("    g_p_" + clsStruct + "_Default = " + clsStruct + "_New();");
    c_.emitLine("return g_p_" + clsStruct + "_Default;");
    c_.dedent();
    c_.emitLine("}");
    c_.emitBlank();
}

// ============================================================
// Fix 099: Public 字段的 COM 读写访问器 (ActiveX DLL)
// ============================================================
// 真 VB6 把类模块的 `Public X As T` 暴露为 property get/let 对 (TypeLib 里同为
// Property). 此前 C3 完全不暴露: cHttpServer 的 Router/RouteBefore/RouteAfter/
// SSE/Database/Statistics 等 Public 字段既不进 IDispatch 方法表也不进 TypeLib,
// 客户端 GetIDsOfNames("Router") 直接失败 → vb6_ComGetProp 返回 NULL → 调用方
// 拿 NULL 当对象解引用 → 0xC0000005 (段错误).
//
// 访问器必须生成在**类模块自己的 .c** 里: dll_entry.c 只有 `struct vb6_cls_X;`
// 前向声明, 属不完整类型, 无法 `me->Fld`. 命名 vb6_cls_<cls>_field_get_<fld> /
// _field_let_<fld>, 由 dll_entry.c 的字段桥接 extern 调用.
//
// 只暴露能直接映射到 vb6_VARIANT 的字段类型; Variant / UDT / 数组 / 外部 COM
// 接口指针字段一律不生成 (宁缺勿错 —— 暴露了但类型映射不对会写出编译不过或
// 语义错误的 C). 收集条件与 semantic_analyzer 的 publicFieldNames 严格一致.
void CCodeGen::emitClassFieldAccessors(Module& module) {
    // ExeComBridge 01: 放开 EXE (原先 if (!isDll_ || ...) return).
    //   EXE 工程也生成 com_entry.c (driver_codegen_dll_entry.inc), 其字段桥接
    //   extern 引用 _field_get_/_let_ —— 访问器实体必须无条件生成, 否则
    //   Instancing 非 Private 且有 Public 字段的 EXE 类 LNK2019.
    //   依赖的 RTL 符号 (vb6_ComObject_FromInstance 等) 由 vb6comserver_obj.c
    //   提供, driver_link.cpp 已无条件链入; 无 COM 引用时为死代码, 链接器剔除.
    if (!isClassModule_) return;

    const std::string clsStruct = "vb6_cls_" + cIdent(moduleName_);

    struct FieldEmit {
        std::string name;                    // 声明原名
        std::vector<std::string> getLines;   // getter 体 (写 r)
        std::vector<std::string> letLines;   // setter 体 (读 value 写 me->fld)
    };
    std::vector<FieldEmit> fields;

    for (auto& decl : module.declarations) {
        if (decl->kind != ASTNodeKind::VariableDecl) continue;
        auto& var = static_cast<VariableDecl&>(*decl);
        // 与 semantic_analyzer.cpp 的 publicFieldNames 收集条件一致 (Fix 187: 含 As New)
        if (var.access != AccessLevel::Public) continue;
        if (var.isWithEvents || var.isDynamicArray || !var.dimensions.empty()) continue;

        const std::string fld = cIdent(var.name);
        const std::string fieldCT = mapTypeRef(var.asType.get());
        const Vb6Type fvt = var.asType ? resolveArrayElemType(var.asType.get()) : Vb6Type::Variant;

        FieldEmit fe;
        fe.name = var.name;

        const bool isClassPtr = fieldCT.size() > 9
            && fieldCT.compare(0, 8, "vb6_cls_") == 0
            && fieldCT[fieldCT.size() - 1] == '*';

        // Fix 187: As New 字段. 真 VB6 把它暴露为 PropertyGet/PutRef; 字段 C 侧是
        // void* (惰性实例化的裸实例指针), 所以 getter 必须自己补实例化, 否则客户端
        // 首次读取拿到空对象. 只有"工程内 MultiUse/SingleUse 类"与"外部 COM 类"
        // 两种目标能安全映射; 其余 (内建集合/未知类型) 退化为空体存根, 宁缺勿错.
        if (var.isNew && var.asType && var.asType->kind == ASTNodeKind::SimpleTypeRef) {
            std::string nTarget = static_cast<SimpleTypeRef*>(var.asType.get())->name;
            size_t nDot = nTarget.find_last_of('.');
            if (nDot != std::string::npos) nTarget = nTarget.substr(nDot + 1);
            Symbol* nSym = lookupModuleDotted(nTarget);
            // 账 #305 §B187 第二腿: 判据问 Symbol::isCoClassTableEntry() (与建表那侧、
            // 装箱腿那份名单同一把尺子) —— 这里发的正是
            // vb6_ComObject_FromBorrowedInstance(vb6_FindCoClassDesc(...))，类不在表里
            // 就会装箱出 NULL 包装器 (= Nothing)。
            const bool nIsCoclass = nSym && nSym->isLateBindClass()
                && !knownControlModuleNames_.count(Symbol::toLower(nSym->name));
            if (nIsCoclass) {
                const std::string tId = cIdent(nSym->name);
                fe.getLines.push_back("if (!me->" + fld + ") me->" + fld + " = (void*)vb6_cls_"
                                      + tId + "_New();  /* As New auto-instantiate */");
                fe.getLines.push_back("r = vb6_VariantObject(vb6_ComObject_FromBorrowedInstance("
                                      "vb6_FindCoClassDesc(\"" + tId + "\"), (void*)me->" + fld + "));");
                fe.letLines.push_back("me->" + fld + " = (value.vt == vb6_vtDispatch) ? "
                                      "vb6_ComObject_GetInstance(value.pdispVal) : NULL;");
            } else if (nSym && nSym->kind == SymbolKind::ComClass) {
                const std::string nProgId = nSym->comProgId.empty() ? nSym->name : nSym->comProgId;
                fe.getLines.push_back("if (!me->" + fld + ") me->" + fld
                                      + " = (void*)vb6_NewObject(L\"" + nProgId
                                      + "\");  /* As New auto-instantiate */");
                fe.getLines.push_back("r = vb6_VariantObject((void*)me->" + fld + ");");
                fe.letLines.push_back("me->" + fld + " = (value.vt == vb6_vtDispatch) ? "
                                      "value.pdispVal : NULL;");
            }
            fields.push_back(fe);
            continue;
        }

        if (isClassPtr) {
            // (a) 工程类实例指针字段 → VT_DISPATCH: 裸实例交 RTL 包装成 IDispatch
            // Fix 188: 借出型包装 —— 实例归宿主类所有, 客户端释放包装器不能销毁它.
            std::string target = (var.asType && var.asType->kind == ASTNodeKind::SimpleTypeRef)
                ? static_cast<SimpleTypeRef*>(var.asType.get())->name : std::string();
            size_t dot = target.find_last_of('.');
            if (dot != std::string::npos) target = target.substr(dot + 1);
            if (target.empty()) continue;
            fe.getLines.push_back("r = vb6_VariantObject(vb6_ComObject_FromBorrowedInstance("
                                  "vb6_FindCoClassDesc(\"" + target + "\"), (void*)me->" + fld + "));");
            fe.letLines.push_back("me->" + fld + " = (" + fieldCT + ")("
                                  "(value.vt == vb6_vtDispatch) ? "
                                  "vb6_ComObject_GetInstance(value.pdispVal) : NULL);");
        } else if (fvt == Vb6Type::String) {
            // (b) 字符串 → VT_BSTR, 必须深拷贝 (BSTR 所有权归实例)
            fe.getLines.push_back("vb6_BSTR_Assign(&r.bstrVal, me->" + fld + ");");
            fe.getLines.push_back("r.vt = vb6_vtBSTR;");
            fe.letLines.push_back("vb6_BSTR_Assign(&me->" + fld + ", "
                                  "(value.vt == vb6_vtBSTR) ? value.bstrVal : NULL);");
        } else if (fvt == Vb6Type::Boolean) {
            // (c) 布尔 → VT_BOOL (VB6 True = -1)
            fe.getLines.push_back("r = vb6_VariantBool(me->" + fld + " ? -1 : 0);");
            fe.letLines.push_back("me->" + fld + " = (value.lVal != 0) ? -1 : 0;");
        } else if (fvt == Vb6Type::Integer) {
            // 账 #305 §B184: 写回收到的 `value.lVal` 恒是 int32, 存进比它窄的这一档
            // 以前发的是裸 C cast ⇒ 40000 静默变 -25536, 而真 VB6 交 error 6 且保住
            // 旧值。范围闸只从 narrowCheckFnForVbType 那一处答 (改前这条链根本不知道
            // 有那张表); 闸的返回类型正是字段类型 (int16_t / uint8_t) ⇒ cast 一并撤掉。
            // ⚠ Long / Boolean 两臂刻意不动: 前者源本就 32 位不截, 后者是归一不是截断。
            fe.getLines.push_back("r = vb6_VariantInt(me->" + fld + ");");
            fe.letLines.push_back("me->" + fld + " = "
                                  + narrowCheckFnForVbType(fvt, nullptr) + "(value.lVal);");
        } else if (fvt == Vb6Type::Byte) {
            fe.getLines.push_back("r = vb6_VariantByte(me->" + fld + ");");
            fe.letLines.push_back("me->" + fld + " = "
                                  + narrowCheckFnForVbType(fvt, nullptr) + "(value.lVal);");
        } else if (fvt == Vb6Type::Long || fieldCT == "int32_t") {
            // (d) Long / 枚举 (mapTypeRef 对 EnumType 返回 int32_t, 底层即 Long)
            fe.getLines.push_back("r = vb6_VariantLong(me->" + fld + ");");
            fe.letLines.push_back("me->" + fld + " = (int32_t)value.lVal;");
        } else if (fvt == Vb6Type::Double) {
            fe.getLines.push_back("r = vb6_VariantDouble(me->" + fld + ");");
            fe.letLines.push_back("me->" + fld + " = (double)value.dblVal;");
        } else if (fvt == Vb6Type::Single) {
            fe.getLines.push_back("r.vt = vb6_vtSingle;");
            fe.getLines.push_back("r.fltVal = me->" + fld + ";");
            fe.letLines.push_back("me->" + fld + " = (float)value.dblVal;");
        } else if (fvt == Vb6Type::Date) {
            fe.getLines.push_back("r.vt = vb6_vtDate;");
            fe.getLines.push_back("r.dblVal = me->" + fld + ";");
            fe.letLines.push_back("me->" + fld + " = (double)value.dblVal;");
        } else if (fvt == Vb6Type::Currency) {
            fe.getLines.push_back("r.vt = vb6_vtCurrency;");
            fe.getLines.push_back("r.cyVal = me->" + fld + ";");
            fe.letLines.push_back("me->" + fld + " = (int64_t)value.cyVal;");
        } else if (fvt == Vb6Type::Object || fieldCT == "void*") {
            // (e) 外部 COM 对象 / As Object 字段 → VT_DISPATCH. 字段里存的就是接口
            //     指针 (Dictionary/Collection 等), 直接传出, 不做包装.
            fe.getLines.push_back("r = vb6_VariantObject((void*)me->" + fld + ");");
            fe.letLines.push_back("me->" + fld + " = (value.vt == vb6_vtDispatch) ? value.pdispVal : NULL;");
        } else if (fvt == Vb6Type::Variant && fieldCT == "vb6_VARIANT") {
            // (f) Variant 字段 → 深拷贝进出. 真 VB6 把 `Public key As Variant` 同样暴露成
            //     Property Get/Let, 值语义是副本. 以前这一档落进下面的空体存根: getter 恒答
            //     Empty, setter 丢弃写入.
            //     实测 tests/ucTreeView: ClsTreeExplorer.OpenPath 逐级比对
            //     `ArrIDLIST(N.Childs(i).key)`, 读回 Empty → ArrIDLIST(0) → 三级全不匹配
            //     → "Open Cursors folder" 既不展开也不选中(只剩根节点), 对话框文本为空.
            fe.getLines.push_back("vb6_VariantCopy(&r, &me->" + fld + ");");
            fe.letLines.push_back("vb6_VariantAssign(&me->" + fld + ", value);");
        }
        // 说明: 判不出可映射 C 类型的字段 (UDT / 接口值类型 / 未知外部类型)
        // 不跳过, 而是生成**空体存根** —— getter 返回 r 的初值 (Empty), setter 忽略
        // 写入. 必须生成定义的原因: dll_entry.c 在另一个编译单元里为 publicFieldNames
        // 无条件建桥接 (那边看不到这里的类型判定), 少一个定义就是 LNK2019 (实测 96 个).
        fields.push_back(fe);
    }

    if (fields.empty()) return;

    c_.emitBlank();
    c_.emitLine("// === Fix 099: Public 字段的 COM 访问器 (Property Get/Let) ===");
    c_.emitBlank();

    for (auto& fe : fields) {
        const std::string fldId = cIdent(fe.name);

        // getter: 返回 vb6_VARIANT (与 dll_entry.c 桥接的 result 缓冲布局兼容)
        c_.emitLine("vb6_VARIANT " + clsStruct + "_field_get_" + fldId + "(" + clsStruct + "* me) {");
        c_.indent();
        c_.emitLine("vb6_VARIANT r = vb6_VariantEmpty();");
        c_.emitLine("if (!me) return r;");
        for (auto& ln : fe.getLines) c_.emitLine(ln);
        c_.emitLine("return r;");
        c_.dedent();
        c_.emitLine("}");

        // setter: 从 vb6_VARIANT 取值写入字段
        c_.emitLine("void " + clsStruct + "_field_let_" + fldId + "(" + clsStruct + "* me, vb6_VARIANT value) {");
        c_.indent();
        c_.emitLine("if (!me) return;");
        for (auto& ln : fe.letLines) c_.emitLine(ln);
        c_.dedent();
        c_.emitLine("}");
        c_.emitBlank();
    }
}

// ============================================================
// P6.4: 接口 vtable + 包装类型生成 (Implements 代码生成)
//
// 账 #305 新账 #464: 表**类型** (`vb6_vtbl_<I>` / `vb6_iface_<I>`) 不再在这里发 —— 它由
// 接口自己那一趟 `emitLegacyIfaceContractTypedefs` 每份模块头一发 + `#ifndef` 守卫,
// 形状读 driver 预扫描的 `legacyIfaceShapes_`。从前这里是「每枚实现类按自家成员声明顺序 +
// 自家 `classMeParam()` harvest 一份同名 typedef」, 一枚接口被 N 枚类实现就发 N 份:
// 真语料 Ray.vbp 实测 54 发 C2011, 且四份表里槽序有两套 —— 「留第一份丢其余」会把三通槽
// 按两套含义发出去, 那不是修法。这里从此只发两样: **本类那一份实例** (按字段名填, 没实现的
// 槽发 438 桩) 与 **带本类名字的 wrap** (`_wrap` 不带实现者名时会撞成 N 份同名函数 C2084)。
// ============================================================

void CCodeGen::emitInterfaceVtable(Module& module) {
    std::string clsStruct = "vb6_cls_" + cIdent(moduleName_);  // Fix 013: VB_Name

    for (auto& impl : module.implements) {
        const std::string& ifaceName = impl->interfaceName;
        // 登记在册的接口 (tB `Interface` 块, 或 Pass A2 认进来的 VB6 .cls 宿主) 由
        // `emitIfaceImplTables` 那条 canonical 路径发: 槽序由接口自己定, `me` 是统一的
        // `vb6_ivref_I*`, 表结构带 guard 只发一份。这里只管登记表查不到的 legacy 接口。
        if (ivLookupIface(ifaceName)) continue;

        // 形状来自那张工程级表; 表里没有 = 本接口没有任何可实现成员 (过去也是 `methods.empty()` 跳过)
        const std::string ifaceFull = ifaceName;
        std::string ifaceShort = ifaceName;
        const size_t shortDot = ifaceName.rfind('.');
        if (shortDot != std::string::npos) ifaceShort = ifaceName.substr(shortDot + 1);
        std::vector<LegacyIfaceSlot> slots = legacyIfaceSlots(ifaceFull);
        const LegacyIfaceShape* shape = nullptr;
        if (legacyIfaceShapes_) {
            auto shapeIt = legacyIfaceShapes_->find(ifaceLower(ifaceFull));
            if (shapeIt == legacyIfaceShapes_->end() && ifaceShort != ifaceFull)
                shapeIt = legacyIfaceShapes_->find(ifaceLower(ifaceShort));
            if (shapeIt != legacyIfaceShapes_->end()) shape = &shapeIt->second;
        }
        if (slots.empty() && ifaceShort != ifaceFull) {
            slots = legacyIfaceSlots(ifaceShort);
            if (!shape && legacyIfaceShapes_) {
                auto shapeIt = legacyIfaceShapes_->find(ifaceLower(ifaceShort));
                if (shapeIt != legacyIfaceShapes_->end()) shape = &shapeIt->second;
            }
        }
        if (slots.empty()) continue;

        const std::string ifaceId = cIdent(ifaceShort);
        const std::string vtblName = "vb6_vtbl_" + ifaceId;
        const std::string ifaceTypeName = "vb6_iface_" + ifaceId;
        const std::string vtblInstance = vtblName + "_for_" + cIdent(moduleName_);  // Fix 013: VB_Name
        const std::string wrapFn = legacyIfaceWrapFn(ifaceName, moduleName_);

        // --- 本类认领: 实现成员按 `<接口名>_成员` 命名, 摘掉前缀 + 带档 = 槽键 ---
        // 键与铸表那趟同源 (ifaceSlotKeyNamed) => 同名属性的 Get 与 Let 各认各的席位。
        // 从前这里是裸名 + `emplace` 首见胜出, 于是「形状来自 A 档、函数来自 B 档」是静默的
        // (账 #305 新账 #489: Let 先声明 => getter 的函数被硬套成 setter 的签名)。
        std::map<std::string, std::string> implOfSlot;
        const std::string ifacePrefix = Symbol::toLower(ifaceName) + "_";
        auto harvest = [&](const std::string& written, const std::string& fnName,
                           ASTNodeKind kind, ProcKind pk) {
            std::string lower = Symbol::toLower(written);
            if (lower.size() <= ifacePrefix.size() ||
                lower.compare(0, ifacePrefix.size(), ifacePrefix) != 0) {
                return;  // 不是本接口那一份成员
            }
            implOfSlot.emplace(ifaceSlotKeyNamed(lower.substr(ifacePrefix.size()), kind, pk), fnName);
        };
        for (auto& decl : module.declarations) {
            if (decl->kind == ASTNodeKind::SubDecl) {
                auto& sub = static_cast<SubDecl&>(*decl);
                harvest(sub.name, cProcName(sub.name, sub.access, isClassModule_ ? moduleName_ : ""),
                        ASTNodeKind::SubDecl, ProcKind::Sub);
            } else if (decl->kind == ASTNodeKind::FunctionDecl) {
                auto& func = static_cast<FunctionDecl&>(*decl);
                harvest(func.name, cProcName(func.name, func.access, isClassModule_ ? moduleName_ : ""),
                        ASTNodeKind::FunctionDecl, ProcKind::Function);
            } else if (decl->kind == ASTNodeKind::PropertyDecl) {
                auto& prop = static_cast<PropertyDecl&>(*decl);
                std::string prefix = "prop_let_";
                if (prop.propKind == ProcKind::PropertyGet) prefix = "prop_get_";
                else if (prop.propKind == ProcKind::PropertySet) prefix = "prop_set_";
                harvest(prop.name, cProcName(prefix + prop.name, prop.access,
                                             isClassModule_ ? moduleName_ : ""),
                        ASTNodeKind::PropertyDecl, prop.propKind);
            }
        }

        // --- 1. 本类那一份表实例 (按字段名填; 没实现的一席发 438 桩) ---
        // 为什么必须发桩而不是留着不填: 表类型现在是工程级一份, 字段必须在; 少填一个
        // 不是错 (C 会把它零初始化) 而是**静默的 NULL 槽** —— 调用点一跑就是原生 AV,
        // 而 VB6 里「这个类没实现这一席」本来就是运行时 438。
        c_.emitBlank();
        c_.emitLine("// Interface vtable instance: " + ifaceName + " for " + module.moduleName);
        std::vector<std::string> entries;
        for (const LegacyIfaceSlot& s : slots) {
            auto it = implOfSlot.find(s.slotKey);
            std::string target;
            if (it != implOfSlot.end()) {
                target = it->second;
            } else {
                target = "vb6_iface_" + ifaceId + "_unimpl_" + s.field + "_" + cIdent(moduleName_);
                c_.emitBlank();
                c_.emitLine("static " + s.retType + " " + target + "(void* me" + s.params + ") {");
                c_.indent();
                if (s.retType != "void") {
                    c_.emitLine(s.retType + " __unimpl = {0};");
                }
                c_.emitLine("vb6_RaiseError(438, NULL);  /* 账 #305 #464: '" + ifaceName + "." +
                            s.field + "' 没由 '" + module.moduleName + "' 实现 */");
                if (s.retType != "void") c_.emitLine("return __unimpl;");
                c_.dedent();
                c_.emitLine("}");
            }
            // me 从 `vb6_cls_<本类>*` 换成 `void*` (表归接口), 填进去要按表那一档 cast。
            entries.push_back("." + s.field + " = (" + s.retType + " (*)(void*" + s.params + "))" +
                              target);
        }
        c_.emitBlank();
        c_.emitLine("static " + vtblName + " " + vtblInstance + " = {");
        c_.indent();
        for (size_t i = 0; i < entries.size(); i++) {
            c_.emitLine(entries[i] + (i + 1 < entries.size() ? "," : ""));
        }
        c_.dedent();
        c_.emitLine("};");

        // --- 2. 包装函数: vb6_iface_IFoo_wrap_<Impl>(obj) → 创建接口引用 ---
        h_.emitBlank();
        h_.emitLine(ifaceTypeName + " " + wrapFn + "(" + clsStruct + "* obj);");
        c_.emitBlank();
        c_.emitLine(ifaceTypeName + " " + wrapFn + "(" + clsStruct + "* obj) {");
        c_.indent();
        c_.emitLine(ifaceTypeName + " iface;");
        c_.emitLine("iface.vtbl = &" + vtblInstance + ";");
        c_.emitLine("iface.obj = obj;");
        c_.emitLine("return iface;");
        c_.dedent();
        c_.emitLine("}");

        // b855: 外部壳代码 (cSubclass/cWindow 的机器码 WndProc) 要的是真 COM
        // 对象布局: 对象首字 = vtable 指针, 槽 7/8 (=0x1c/0x20) 直接对齐
        // iSubclass.After/Before。`vb6_iface_<I>` 只有 2 槽且首字也是 vtbl,
        // 但壳代码调用时会把 self 当对象指针传进来; 本适配表每条槽先解出
        // `obj` (= 类实例 me), 再转调真正的实现成员。每个实例的适配视图
        // 存在类结构体的 `__legacy_com_<I>` 槽里, 生命周期随实例。
        if (shape) {
            std::vector<Decl*> slotSigs;
            for (const Decl* sig : shape->slots) {
                if (!sig) continue;
                ASTNodeKind sk = sig->kind;
                if (sk == ASTNodeKind::SubDecl || sk == ASTNodeKind::FunctionDecl
                    || sk == ASTNodeKind::PropertyDecl) {
                    slotSigs.push_back(const_cast<Decl*>(sig));
                }
            }
            if (slotSigs.size() == slots.size()) {
                c_.emitBlank();
                c_.emitLine("// === legacy COM adapter for class " + module.moduleName + " : " + ifaceName + " ===");
                std::vector<std::string> adapterEntries;
                for (size_t si = 0; si < slots.size(); si++) {
                    const LegacyIfaceSlot& s = slots[si];
                    Decl* sig = slotSigs[si];
                    const std::string thunk = "vb6_legacy_comimpl_" + cIdent(moduleName_) + "_"
                                              + ifaceId + "_" + s.field;
                    auto it = implOfSlot.find(s.slotKey);
                    c_.emitLine("static " + s.retType + " __stdcall " + thunk + "(void* self" + s.params + ") {");
                    c_.indent();
                    c_.emitLine("vb6_iface_" + ifaceId + "* __iface = (vb6_iface_" + ifaceId + "*)self;");
                    c_.emitLine("vb6_cls_" + cIdent(moduleName_) + "* me = __iface ? (vb6_cls_"
                                + cIdent(moduleName_) + "*)__iface->obj : (vb6_cls_" + cIdent(moduleName_) + "*)0;");
                    if (s.retType != "void") c_.emitLine(s.retType + " __r = {0};");
                    c_.emitLine("if (!me) { vb6_RaiseError(91, NULL); "
                                + std::string(s.retType == "void" ? "return;" : "return __r;") + " }");
                    if (it == implOfSlot.end()) {
                        c_.emitLine("vb6_RaiseError(438, NULL);  /* '" + ifaceName + "." + s.field + "' 未实现 */");
                        if (s.retType != "void") c_.emitLine("return __r;");
                    } else {
                        std::string fwd = ivForwardArgs(*sig);  // 带前置 ", "
                        const std::string call = it->second + "(me" + fwd + ")";
                        if (s.retType == "void") c_.emitLine(call + ";");
                        else c_.emitLine("return " + call + ";");
                    }
                    c_.dedent();
                    c_.emitLine("}");
                    adapterEntries.push_back("(void*)&" + thunk);
                }
                const std::string adapterVtbl = "vb6_comvtbladapter_" + cIdent(moduleName_) + "_" + ifaceId;
                c_.emitLine("static void* " + adapterVtbl + "["
                            + std::to_string(7 + adapterEntries.size()) + "] = {");
                c_.indent();
                c_.emitLine("NULL, NULL, NULL, NULL, NULL, NULL, NULL,");
                for (size_t i = 0; i < adapterEntries.size(); i++)
                    c_.emitLine(adapterEntries[i] + (i + 1 < adapterEntries.size() ? "," : ""));
                c_.dedent();
                c_.emitLine("};");
                const std::string helper = "vb6_legacy_com_iface_" + cIdent(moduleName_) + "_" + ifaceId;
                c_.emitLine("static vb6_iface_" + ifaceId + "* " + helper + "(vb6_cls_"
                            + cIdent(moduleName_) + "* me) {");
                c_.indent();
                c_.emitLine("if (!me) return NULL;");
                c_.emitLine("if (!me->__legacy_com_" + ifaceId + ".vtbl) {");
                c_.indent();
                c_.emitLine("me->__legacy_com_" + ifaceId + ".vtbl = (" + vtblName + "*)" + adapterVtbl + ";");
                c_.emitLine("me->__legacy_com_" + ifaceId + ".obj = (void*)me;");
                c_.dedent();
                c_.emitLine("}");
                c_.emitLine("return &me->__legacy_com_" + ifaceId + ";");
                c_.dedent();
                c_.emitLine("}");
            }
        }
    }
}


// ============================================================
// P6.6: ActiveX DLL代码生成
// ============================================================


} // namespace vb6c3

