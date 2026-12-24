// driver_semantics.cpp - C3 编译器驱动: 语义分析阶段
// 2026-09-17 从 src/driver/driver.cpp 纯搬移（逐行未改）：
//   原第 867~1190 行

#include "driver/driver.hpp"
#include "common/diagnostics.hpp"
#include "semantics/semantic_analyzer.hpp"
#include <iostream>
#include <algorithm>
#include <functional>
#include <unordered_set>
#include <unordered_map>

namespace vb6c3 {

namespace {

// get/put 同名冲突保护 (2026-09-18): 类型库里 VB6 的公开字段与读写属性是
// get_X + put_X 一对 FUNCDESC (同 memid、同名字), 而 comMethods 按小写名索引 ——
// 后写入的 put/putref 会覆盖 getter 的签名: returnType 退化成 Empty (VT_VOID),
// isPropertyGet 变 false。于是 obj.Prop.Method() 这类链式访问被判成"标量取值",
// 再对 int16_t 拼 C 结构体成员访问 → C2224 (vbman-demo 的 ctx.Request.QueryString)。
// 读取路径只认 getter; 属性写入走名字化的晚绑定, 不查 comMethods, 故让 getter 优先。
// 两枚签名之间「读取方真会用的东西」是否不同: getter 标志、返回档、形参表 (名 / 型 / 方向)。
// 只有这里变了, 「谁赢」才是一个会改掉发码的决定; 其余的覆盖只是同一份答案写了两遍 ——
// 实测全语料 994 次同类覆盖 (Dictionary / IDictionary 的 item: put_Item 与 putref_Item 折成同一个
// 小写键) 三项全同, 所以它们不许响 (响了就是噪声, 见 scripts/check_com_sig_collision_policy.ps1)。
bool comSigReadShapeDiffers(const Symbol::ComMethodSig& oldSig, const Symbol::ComMethodSig& newSig) {
    if (oldSig.isPropertyGet != newSig.isPropertyGet) return true;
    if (oldSig.returnType != newSig.returnType) return true;
    if (oldSig.params.size() != newSig.params.size()) return true;
    for (size_t i = 0; i < oldSig.params.size(); i++) {
        if (oldSig.params[i].name != newSig.params[i].name) return true;
        if (oldSig.params[i].type != newSig.params[i].type) return true;
        if (oldSig.params[i].isByVal != newSig.params[i].isByVal) return true;
    }
    return false;
}

// 账 #b851 (KafraDesk 簇 D/A3): typelib TKIND_MODULE 里带 [dllimport] 入口的函数
//   (WinSubHook.tlb 的 Gdi32/Kernel32/User32 模块函数 = VB6 的全局 Win32 API 声明) →
//   内置 DeclareSub/DeclareFunc 符号, 指向 RTL 转发桩 vb6_di_<入口>。
//   放在注入块外构造 Symbol: scripts/check_typelib_payload_writers.ps1 只扫描
//   buildSharedTypelibSymbols 函数体里的 `auto X = make_unique<Symbol>` 字段写点,
//   这里写 params 不会把 params 误收进"核心 payload 字段"名单。
static Vb6Type typelibAbiToVb6(const std::string& abi, const std::string& typeName,
                               const std::unordered_map<std::string, std::string>& records) {
    if (abi.empty()) return Vb6Type::Long;
    if (abi == "void") return Vb6Type::Void;
    if (abi == "int8_t") return Vb6Type::SByte;
    if (abi == "uint8_t") return Vb6Type::Byte;
    if (abi == "int16_t") return Vb6Type::Integer;
    if (abi == "uint16_t") return Vb6Type::UInteger;
    if (abi == "int32_t") return Vb6Type::Long;
    if (abi == "uint32_t") return Vb6Type::ULong;
    if (abi == "int64_t") return Vb6Type::LongLong;
    if (abi == "uint64_t") return Vb6Type::ULongLong;
    if (abi == "float") return Vb6Type::Single;
    if (abi == "double") return Vb6Type::Double;
    if (abi == "BSTR") return Vb6Type::String;
    if (abi == "VARIANT") return Vb6Type::Variant;
    if (!abi.empty() && abi.back() == '*') return Vb6Type::LongPtr;
    if (!typeName.empty()) {
        auto rit = records.find(Symbol::toLower(typeName));
        if (rit != records.end()) return Vb6Type::UserDefinedType;
    }
    return Vb6Type::Long;
}

// DI 桩 extern 原型里的 C 形参类型: 指针一律 void* (调用点已按 Declare 口径发 (void*)&…/
// char* 缓冲, 与 RTL 桩体各形参宽度一致); 标量一律 intptr_t (x86 与 int32_t 同宽, 与
// gen_di_stubs 产出的桩签名同口径); 浮点保持原样。
static std::string typelibDiProtoType(const std::string& abi) {
    if (abi == "float" || abi == "double") return abi;
    if (abi.empty()) return "intptr_t";
    if (abi == "char*" || abi == "wchar_t*" || abi.back() == '*') return "void*";
    return "intptr_t";
}

static std::unique_ptr<Symbol> makeTypelibDllImportSymbol(
    const ComMemberInfo& func,
    const std::unordered_map<std::string, std::string>& records,
    std::string& outTarget, std::string& outProto) {
    if (!func.hasDllEntry || func.dllEntry.empty()) return nullptr;
    std::string sanitized;
    for (char c : func.dllEntry) {
        if (std::isalnum(static_cast<unsigned char>(c)) || c == '_') sanitized += c;
        else sanitized += '_';
    }
    if (sanitized.empty()) return nullptr;
    if (std::isdigit(static_cast<unsigned char>(sanitized[0]))) sanitized = "ord_" + sanitized;
    outTarget = "vb6_di_" + sanitized;

    const bool isVoidRet = (func.returnAbiType == "void" || func.returnAbiType.empty());
    Vb6Type retVb6 = isVoidRet
        ? Vb6Type::Void
        : typelibAbiToVb6(func.returnAbiType, func.returnTypeName, records);
    auto sym = std::make_unique<Symbol>(
        isVoidRet ? SymbolKind::DeclareSub : SymbolKind::DeclareFunc,
        func.realName.empty() ? func.name : func.realName,
        retVb6, SourceLocation{}, AccessLevel::Public);
    sym->isBuiltin = true;

    std::vector<ParameterInfo> pis;
    std::string protoParams;
    for (size_t pi = 0; pi < func.params.size(); pi++) {
        const ComParamInfo& param = func.params[pi];
        const std::string& abi = param.abiType;
        ParameterInfo info;
        info.name = param.name.empty() ? ("p" + std::to_string(pi)) : param.name;
        info.isOptional = param.isOptional;
        if (abi == "char*" || abi == "wchar_t*") {
            // ByVal String (LPSTR/LPWSTR): LPSTR 由 isDeclareAnsiCall 做 BSTR→ANSI 编组,
            // LPWSTR 原样传 BSTR 指针 (两者 ABI 都是单个指针, 原型统一 void*)。
            info.type = Vb6Type::String;
            info.typeRefName = "String";
            info.isByVal = true;
        } else if (abi.empty() || abi == "void*") {
            // As Any (ByRef Any): 调用点走 Declare 的 As Any 取址分支 (变量/字段链取址)。
            info.type = Vb6Type::Unknown;
            info.isByVal = false;
            info.comAbiPointer = true;
        } else if (param.direction == ComParamDir::In
                   && !param.typeName.empty()
                   && abi.size() == param.typeName.size() + 2
                   && abi.compare(0, param.typeName.size(), param.typeName) == 0
                   && abi.compare(param.typeName.size(), 2, "**") == 0) {
            // TLB [in] interface pointer (e.g. D3DXCreateSprite(pDevice As Direct3DDevice9, ...)):
            // abiTypeOf() already appends '*' for TKIND_INTERFACE and VT_PTR appends another '*',
            // producing "Direct3DDevice9**". VB passes the interface pointer ByVal; treating it
            // as ByRef LongPtr emitted `&CWD3DDevice9` (address of the pointer variable) and
            // d3dx9 dereferenced garbage. Keep it an Object ByVal arg (same as single-'*' case).
            info.type = Vb6Type::Object;
            info.typeRefName = param.typeName;
            info.isByVal = true;
            info.comAbiPointer = false;
        } else if (abi.back() == '*') {
            // 指针形参 = ByRef: 记录指针 → ByRef UDT (调用点发 (void*)&(var));
            // 标量指针 → ByRef 标量; COM 接口指针 → ByVal 对象指针。
            info.comAbiPointer = true;
            info.isByVal = false;
            std::string base = abi.substr(0, abi.size() - 1);
            auto rit = records.find(Symbol::toLower(base));
            if (rit != records.end()) {
                info.type = Vb6Type::UserDefinedType;
                info.typeRefName = rit->second;
            } else if (base == "BSTR") {
                info.type = Vb6Type::String;
                info.typeRefName = "String";
            } else if (base == "VARIANT") {
                info.type = Vb6Type::Variant;
            } else if (base == "IUnknown" || base == "IDispatch"
                       || (!param.typeName.empty() && base == param.typeName)) {
                info.type = Vb6Type::Object;
                info.typeRefName = param.typeName;
                info.isByVal = true;
                info.comAbiPointer = false;
            } else {
                info.type = typelibAbiToVb6(base, std::string(), records);
            }
        } else {
            info.isByVal = true;
            info.type = typelibAbiToVb6(abi, param.typeName, records);
            if (info.type == Vb6Type::UserDefinedType) {
                info.typeRefName = records.at(Symbol::toLower(param.typeName));
            } else if (info.type == Vb6Type::String) {
                info.typeRefName = "String";
            }
        }
        pis.push_back(std::move(info));
        if (pi > 0) protoParams += ", ";
        protoParams += typelibDiProtoType(abi);
    }
    sym->W().params = std::move(pis);

    std::string retC = isVoidRet ? "void" : typelibDiProtoType(func.returnAbiType);
    // 返回值窄整型 (RegisterClassEx → ATOM/int16_t) 与 RTL 桩返回类型逐字一致;
    // 其余标量/句柄统一 intptr_t (与 RTL DI 桩族同口径)。
    if (!isVoidRet && (func.returnAbiType == "int16_t" || func.returnAbiType == "uint16_t"
                       || func.returnAbiType == "int8_t" || func.returnAbiType == "uint8_t")) {
        retC = func.returnAbiType;
    }
    outProto = "extern " + retC + " __stdcall " + outTarget + "("
             + (protoParams.empty() ? "void" : protoParams) + ");";
    return sym;
}

void insertComMethod(Symbol& sym, const std::string& key, Symbol::ComMethodSig sig,
                     ComMemberKind kind) {
    bool incomingSetter = (kind == ComMemberKind::PropertyPut
                        || kind == ComMemberKind::PropertyPutRef);
    auto it = sym.P().comMethods.find(key);
    if (incomingSetter && it != sym.P().comMethods.end() && it->second.isPropertyGet) {
        return;  // 已有 getter, setter 不得覆盖
    }
    // 账 #245 / §B94 的政策就两条: ① getter 永远赢 over setter (上面那道闸, 两向都对); ② 其余的覆盖今天
    // **没有任何政策**: 赢家决定的是返回档 (发 vb6_ComGet* 哪一种) 与 ByRef 对象出参探测用的形参表, 两处
    // 都静默。响完仍然后写覆盖 —— 这一声是等实物来定政策的哨子, 不是判死。
    // 实测分界 (全 396 份输入): blessed 那一向 put->get 21930 次; 同类 put->put 994 次 (put_Item 与
    // putref_Item 折成同一个小写键, 读形三项全同) —— 两种都不许响。响的只剩「读形真的变了、又不是
    // blessed 那一向」那一种 (实测语料 0 次)。
    {
        bool exists = (it != sym.P().comMethods.end());
        // 注意顺序: 先判存在, 再解引用 it->second —— 反过来就是把 end() 迭代器当元素读
        // (本机实测: 每台输入一进来就 0xC0000409 崩在 insertComMethod 里)。
        bool oldSetter = exists && (it->second.isPropertyPut || it->second.isPropertyPutRef);
        bool incomingGetter = (kind == ComMemberKind::PropertyGet);
        bool blessed = (exists && oldSetter && incomingGetter);
        if (exists && !blessed && comSigReadShapeDiffers(it->second, sig)) {
            std::cerr << "C3: COMSIG-AMBIG sym=" << sym.name << " name=" << key
                      << " old(get=" << (it->second.isPropertyGet ? 1 : 0)
                      << " rt=" << static_cast<int>(it->second.returnType)
                      << " n=" << it->second.params.size() << ")"
                      << " new(get=" << (incomingGetter ? 1 : 0)
                      << " rt=" << static_cast<int>(sig.returnType)
                      << " n=" << sig.params.size() << ")"
                      << " memid=" << it->second.memid << "/" << sig.memid
                      << " vt=" << it->second.vtableIndex << "/" << sig.vtableIndex
                      << std::endl;
        }
    }
    sym.W().comMethods[key] = std::move(sig);
}

} // namespace

// 账 #278 §B110: 工程内窗体模块名（小写）的**唯一**建造点。语义层的"裸名位放行"与发码侧那台
// cgen 的 knownFormModuleNames_ 都从这里拿 —— 两边各扫一遍 modules_ 就是两份权威。
std::unordered_set<std::string> Driver::collectFormModuleNames() const {
    std::unordered_set<std::string> names;
    for (const auto& module : modules_) {
        if (module && module->isFormModule && !module->moduleName.empty()) {
            names.insert(Symbol::toLower(module->moduleName));
        }
    }
    return names;
}

// 账 #b848 (KafraDesk 簇 A1): 已加载 typelib 的"限定名"集合 (小写), 下发给每台 cgen。
//   VB6 允许 `LibName.Member` / `LibName.EnumType.Member` 用类型库名作限定符 (如 WinSubHook)。
//   收集每个已加载 typelib 的: 库文档名(name)、VB 工程名(typeLibProjectName)、各 TKIND_MODULE
//   名、以及 .tlb 文件名 stem —— 这些都是 VB6 里可能出现在 `.` 左侧的限定名。空集 = cgen 不激活
//   这条识别 → 既有工程零漂移。
std::unordered_set<std::string> Driver::collectTypelibLibNames() const {
    std::unordered_set<std::string> names;
    if (!typelibParser_) return names;
    auto addLower = [&](const std::string& s) {
        std::string lo = Symbol::toLower(s);
        if (lo.empty()) return;
        // 限定名必须是单一标识符样 (无空格/标点); "Microsoft Scripting Runtime" 之类跳过。
        for (char c : lo) {
            if (!(c == '_' || c == '$' || c == '?' || c == '@' ||
                  std::isalnum(static_cast<unsigned char>(c)))) return;
        }
        names.insert(lo);
    };
    for (const auto& tl : typelibParser_->cachedResults()) {
        if (!tl) continue;
        addLower(tl->name);
        addLower(tl->typeLibProjectName);
        for (const auto& mod : tl->modules) if (mod) addLower(mod->name);
        // .tlb 文件名 stem (WinSubHook.tlb -> WinSubHook)
        if (!tl->tlbPath.empty()) {
            std::filesystem::path p(utf8ToPath(tl->tlbPath));
            addLower(p.stem().u8string());
        }
    }
    return names;
}

// 账 §56.48: 工程内**用户控件 (.ctl) 模块名**（小写）的**唯一**建造点 —— 与
// collectFormModuleNames 同形: 驱动扫一遍 modules_ 建一张表, 下发给每台 cgen。
// 发码侧那一问「这个 WithEvents 的源类是不是 UC」只读它 (不许第二处各扫一遍 modules_
// —— 那就是两份权威, 改一边漏一边)。
std::unordered_set<std::string> Driver::collectControlModuleNames() const {
    std::unordered_set<std::string> names;
    for (const auto& module : modules_) {
        if (module && module->isUserControlDoc() && !module->moduleName.empty()) {
            names.insert(Symbol::toLower(module->moduleName));
        }
    }
    return names;
}

// b820: 跨模块 Declare ANSI 编组名集 —— 扫描所有模块的 DeclareDecl, 收非-wide 的 VB 名。
// 与 cgen_decl_api.cpp 发码处 `knownDeclareAnsi_.insert(funcLower)` 同源 (那边只覆盖
// 声明所在模块; 此并集下发给每个 CCodeGen, 修跨模块调用如 libxl 的 String→LPSTR 缺口)。
std::unordered_set<std::string> Driver::collectDeclareAnsiNames() const {
    std::unordered_set<std::string> names;
    for (const auto& module : modules_) {
        if (!module) continue;
        for (const auto& d : module->declarations) {
            if (!d || d->kind != ASTNodeKind::DeclareDecl) continue;
            auto& dd = static_cast<DeclareDecl&>(*d);
            if (dd.isWide || dd.name.empty()) continue;  // ai/024: DeclareWide 不做 ANSI 转换
            names.insert(Symbol::toLower(dd.name));
        }
    }
    // 账 #b851: typelib TKIND_MODULE 里带 [dllimport] 入口、且带 LPSTR (abiType "char*")
    //   ByVal 字符串形参的函数 (WinSubHook 的 CreateWindowEx/GetModuleHandle/GetProcAddress/
    //   LoadLibrary/UnregisterClass) 同样进名集 —— 调用点要按 ByVal String 做 BSTR→ANSI 编组。
    if (typelibParser_) {
        for (const auto& tl : typelibParser_->cachedResults()) {
            if (!tl) continue;
            for (const auto& mod : tl->modules) {
                if (!mod) continue;
                for (const auto& f : mod->functions) {
                    if (!f.hasDllEntry || f.dllEntry.empty() || f.name.empty()) continue;
                    bool hasAnsiStr = false;
                    for (const auto& p : f.params) {
                        if (p.abiType == "char*") { hasAnsiStr = true; break; }
                    }
                    if (hasAnsiStr) names.insert(Symbol::toLower(f.name));
                }
            }
        }
    }
    return names;
}

// P6.3 共享化 (2026-11): 类型库符号的**唯一**建造点。
//
// 共享化之前这段代码在每个模块的循环里各跑一遍 —— 实测 539 模块 × 3042 符号
// ≈ 164 万 Symbol ≈ 12 GB 峰值, PhotoDemon 在 16 GB runner 上只能勉强跑完。
// 现在只造一份 SymbolTable (typelibTable_), 各模块的 SymbolTable 通过
// setSharedScope() 以**非拥有只读回退**共享它; 本地符号永远优先命中。
//
// 为什么可以共享 (写点审计的结论): 类型库符号的 payload 字段 (comIidStr /
// comVtblBase / comMethods / constIntValue / comSource* / comModule* / eventNames
// 这一批) 全仓只有本函数一处写点; 分析与发码阶段对它们只读。唯一落在查表所得
// Symbol 上的写是 isReferenced=true, 而它的消费者只认 Variable/Constant, 永不命中
// 这 6 种 kind。scripts/check_typelib_payload_writers.ps1 把"payload 只读"钉成断言。
void Driver::buildSharedTypelibSymbols() {
    typelibTable_.reset();
    if (!typelibParser_) return;
    typelibTable_ = std::make_unique<SymbolTable>(*diag_);
    SymbolTable& tab = *typelibTable_;

    for (auto& tl : typelibParser_->cachedResults()) {
        for (auto& cc : tl->coclasses) {
            // 注册ComClass符号
            auto sym = std::make_unique<Symbol>(
                SymbolKind::ComClass, cc->name, Vb6Type::Object,
                SourceLocation{}, AccessLevel::Public);
            sym->isBuiltin = true;
            sym->comClsidStr = cc->clsidStr;
            sym->comProgId = cc->progId;
            sym->comDefaultIfaceName = cc->defaultIfaceName;
            sym->comIsAppObject = cc->isAppObject;

            // 复制默认接口的方法签名到ComClass
            if (cc->defaultIface) {
                sym->comIidStr = cc->defaultIface->iidStr;
                sym->comIsDual = cc->defaultIface->isDual;
                sym->comVtblBase = cc->defaultIface->isDispatch ? 7 : 3;

                // P24-10: 传播默认成员名 (DISPID_VALUE=0)
                sym->comDefaultMemberName = cc->defaultIface->defaultMemberName;
                sym->comDefaultMemberRealName = cc->defaultIface->defaultMemberRealName;

                for (auto& member : cc->defaultIface->members) {
                    Symbol::ComMethodSig sig;
                    sig.realName = member.realName;
                    sig.memid = member.memid;
                    sig.vtableIndex = member.vtableIndex;
                    sig.returnType = member.returnType;
                    sig.isPropertyGet = (member.kind == ComMemberKind::PropertyGet);
                    sig.isPropertyPut = (member.kind == ComMemberKind::PropertyPut);
                    sig.isPropertyPutRef = (member.kind == ComMemberKind::PropertyPutRef);
                    for (auto& param : member.params) {
                        ParameterInfo pi;
                        pi.name = param.name;
                        pi.type = param.type;
                        pi.isByVal = (param.direction == ComParamDir::In);
                        pi.isOptional = param.isOptional;
                        pi.isRetVal = (param.direction == ComParamDir::RetVal);
                        pi.isComOut = (param.direction == ComParamDir::Out
                                    || param.direction == ComParamDir::InOut
                                    || param.direction == ComParamDir::RetVal);
                        pi.comTypeName = param.typeName;
                    pi.comAbiPointer = (!param.abiType.empty() && param.abiType.back() == '*');
                        sig.params.push_back(std::move(pi));
                    }
                    insertComMethod(*sym, member.name, std::move(sig), member.kind);
                }
                // 填充memberNames (类成员名列表, 兼容现有逻辑)
                for (auto& member : cc->defaultIface->members) {
                    sym->W().memberNames.push_back(member.realName);
                }
            }

            // P13.23: 填充事件源接口信息 (用于外部COM WithEvents)
            if (!cc->defaultSourceIfaceName.empty()) {
                sym->comHasSourceIface = true;
                sym->comSourceIfaceName = cc->defaultSourceIfaceName;
                if (cc->defaultSourceIface) {
                    sym->comSourceIfaceIid = cc->defaultSourceIface->iidStr;
                    sym->comSourceIfaceIsDispOnly = cc->defaultSourceIface->isDispatch;
                    for (auto& member : cc->defaultSourceIface->members) {
                        sym->eventNames.push_back(member.realName);
                        sym->comEventDispids[Symbol::toLower(member.name)] = member.memid;
                        Symbol::ComMethodSig sig;
                        sig.realName = member.realName;
                        sig.memid = member.memid;
                        sig.vtableIndex = member.vtableIndex;
                        sig.returnType = member.returnType;
                        for (auto& param : member.params) {
                            ParameterInfo pi;
                            pi.name = param.name;
                            pi.type = param.type;
                            pi.isByVal = (param.direction == ComParamDir::In);
                            pi.isOptional = param.isOptional;
                            pi.isRetVal = (param.direction == ComParamDir::RetVal);
                            pi.isComOut = (param.direction == ComParamDir::Out
                                        || param.direction == ComParamDir::InOut
                                        || param.direction == ComParamDir::RetVal);
                            pi.comTypeName = param.typeName;
                    pi.comAbiPointer = (!param.abiType.empty() && param.abiType.back() == '*');
                            sig.params.push_back(pi);
                        }
                        sym->W().comSourceMethods[Symbol::toLower(member.name)] = std::move(sig);
                    }
                }
            }
            tab.define(std::move(sym));
        }

        // 也注册ComInterface符号
        for (auto& iface : tl->interfaces) {
            auto sym = std::make_unique<Symbol>(
                SymbolKind::ComInterface, iface->name, Vb6Type::Object,
                SourceLocation{}, AccessLevel::Public);
            sym->isBuiltin = true;
            sym->comIidStr = iface->iidStr;
            sym->comIsDual = iface->isDual;
            sym->comVtblBase = iface->isDispatch ? 7 : 3;

            for (auto& member : iface->members) {
                Symbol::ComMethodSig sig;
                sig.realName = member.realName;
                sig.memid = member.memid;
                sig.vtableIndex = member.vtableIndex;
                sig.returnType = member.returnType;
                sig.isPropertyGet = (member.kind == ComMemberKind::PropertyGet);
                sig.isPropertyPut = (member.kind == ComMemberKind::PropertyPut);
                sig.isPropertyPutRef = (member.kind == ComMemberKind::PropertyPutRef);
                for (auto& param : member.params) {
                    ParameterInfo pi;
                    pi.name = param.name;
                    pi.type = param.type;
                    pi.isByVal = (param.direction == ComParamDir::In);
                    pi.isOptional = param.isOptional;
                    pi.isRetVal = (param.direction == ComParamDir::RetVal);
                    pi.isComOut = (param.direction == ComParamDir::Out
                                || param.direction == ComParamDir::InOut
                                || param.direction == ComParamDir::RetVal);
                    pi.comTypeName = param.typeName;
                    pi.comAbiPointer = (!param.abiType.empty() && param.abiType.back() == '*');
                    sig.params.push_back(std::move(pi));
                }
                insertComMethod(*sym, member.name, std::move(sig), member.kind);
            }

            tab.define(std::move(sym));
        }

        // Fix 018 → b818: 注册COM枚举成员为EnumMember符号 (TextCompare/adStateClosed 等)
        // COM 类型库的 TKIND_ENUM 解析后, 成员作为全局可见命名常量注入符号表.
        // hasConstValue=true 使 cgen 发出数值 (经 Fix 017-P1/P3 路径), 避免裸名 C2065.
        // b818: 对齐 VB6 —— 引用类型库时整个库的 public enum 成员都纳入工程命名空间
        // (与是否被引用无关), 故去掉旧「整库 totalEnumMembers<=1000」上限. oleexp.tlb
        // 有 2324 enum / 21601 成员, 旧 guard 会一刀切砍掉 SFGAO_/SIGDN_/SIIGBF_/
        // IEIFLAG_/GIL_/MAX_PATH/S_OK/NOERROR 等 shell 常量 → VB3001 + 生成 C2065.
        // tab.define 已内建「同名先到先得 + 工程内声明优先于引用库」, 全量注册无需额外
        // 去重; 既有小库 (stdole/ComctlLib/Scripting/… 均 <1000, 本就已全量注册) 行为
        // 不变, 无 emit 漂移. 保留单 enum 级判据以防御未来 MSHTML 式超大单 enum.
        for (auto& en : tl->enums) {
            // 枚举**类型名**也注册 (EnumType): 限定形式 `EnumType.成员`
            // (XTPCommandBarsSpecialCommands.XTP_ID_RIBBONCONTROLTAB) 靠
            // m22 Fix 084y-8 拦截, 判据是 object 标识符的符号 kind==EnumType。
            // 此前只注册成员 ⇒ 类型名未声明 (VB3001) 且限定式发成
            // vb6_<Enum>_<Member> 平铺名 (C2065, Outlook2013 frmMain:1080)。
            {
                auto enumTypeSym = std::make_unique<Symbol>(
                    SymbolKind::EnumType, en->name, Vb6Type::Long,
                    SourceLocation{}, AccessLevel::Public);
                enumTypeSym->isBuiltin = true;
                tab.define(std::move(enumTypeSym));
            }
            for (auto& m : en->members) {
                auto enumSym = std::make_unique<Symbol>(
                    SymbolKind::EnumMember, m.name, Vb6Type::Long,
                    SourceLocation{}, AccessLevel::Public);
                enumSym->isBuiltin = true;
                enumSym->hasConstValue = true;
                enumSym->constIntValue = m.value;
                enumSym->constType = Vb6Type::Long;
                tab.define(std::move(enumSym));
            }
        }
        // Fix 084m: ADODB 非标准别名。类型库 ExecuteOptionEnum 只有 adAsyncExecute(=16),
        // 但源码 (cDatabase.Exec) 使用 adExecuteAsync; 未注册时生成裸名 → C2065。
        {
            std::string tlPathLower = tl->tlbPath;
            std::transform(tlPathLower.begin(), tlPathLower.end(), tlPathLower.begin(), ::tolower);
            bool isAdodb = tlPathLower.find("msado") != std::string::npos
                || tl->typeLibProjectName.find("ADODB") != std::string::npos;
            if (isAdodb) {
                static const std::vector<std::pair<const char*, long>> adodbAliases = {
                    {"adExecuteAsync", 16},
                };
                for (auto& al : adodbAliases) {
                    std::string alLower = al.first;
                    std::transform(alLower.begin(), alLower.end(), alLower.begin(), ::tolower);
                    if (!tab.lookupModule(alLower)) {
                        auto enumSym = std::make_unique<Symbol>(
                            SymbolKind::EnumMember, al.first, Vb6Type::Long,
                            SourceLocation{}, AccessLevel::Public);
                        enumSym->isBuiltin = true;
                        enumSym->hasConstValue = true;
                        enumSym->constIntValue = al.second;
                        enumSym->constType = Vb6Type::Long;
                        tab.define(std::move(enumSym));
                    }
                }
            }
        }
    }

    // 通用纯 vtable / TypeLib 支持：把 TypeLib 导出的 TKIND_RECORD 注册为内置 UDT 符号，
    // 供 VB 源码使用（如 oleexp.tlb 的 UUID / POINT / RECT / SIZE / PROPERTYKEY）。
    // 优先级: 工程内 `Type` 声明 > TypeLib record —— 与工程类型同名的 record 跳过注册
    // (以及 buildRawVtableAbiMaps 不导入)，否则会给工程类型再生成一份同名 vb6_type_*。
    std::unordered_set<std::string> projectUdtLower;
    for (auto& mod : modules_) {
        if (!mod) continue;
        for (auto& decl : mod->declarations) {
            if (decl && decl->kind == ASTNodeKind::TypeDecl) {
                auto& td = static_cast<TypeDecl&>(*decl);
                if (!td.name.empty()) projectUdtLower.insert(Symbol::toLower(td.name));
            }
        }
    }
    std::unordered_map<std::string, std::string> typelibRecordCanonical;
    for (auto& tlRec : typelibParser_->cachedResults()) {
        if (!tlRec) continue;
        for (auto& rec : tlRec->records) {
            if (!rec || rec->name.empty()) continue;
            std::string lo = Symbol::toLower(rec->name);
            if (!typelibRecordCanonical.count(lo)) typelibRecordCanonical.emplace(lo, rec->name);
        }
    }
    for (auto& tlRec : typelibParser_->cachedResults()) {
        if (!tlRec) continue;
        for (auto& rec : tlRec->records) {
            if (!rec || rec->name.empty()) continue;
            std::string recLower = Symbol::toLower(rec->name);
            if (projectUdtLower.count(recLower)) continue;
            if (tab.lookupModule(recLower)) continue;
            std::unique_ptr<Symbol> recSym(new Symbol(
                SymbolKind::UserDefinedType, rec->name, Vb6Type::UserDefinedType,
                SourceLocation{}, AccessLevel::Public));
            recSym->isBuiltin = true;
            for (auto& f : rec->fields) {
                Symbol::UdtMemberInfo mi;
                mi.name = f.name;
                auto recField = typelibRecordCanonical.find(Symbol::toLower(f.abiType));
                if (recField != typelibRecordCanonical.end()) {
                    mi.type = Vb6Type::UserDefinedType;
                    mi.typeRefName = recField->second;
                }
                else if (f.abiType == "double" || f.abiType == "float") mi.type = Vb6Type::Double;
                else if (f.abiType == "int16_t" || f.abiType == "uint16_t") mi.type = Vb6Type::Integer;
                else if (f.abiType == "int8_t" || f.abiType == "uint8_t") mi.type = Vb6Type::Byte;
                else if (f.abiType == "int64_t" || f.abiType == "uint64_t"
                         || f.abiType.find('*') != std::string::npos) mi.type = Vb6Type::LongPtr;
                else mi.type = Vb6Type::Long;
                if (!f.arrayDims.empty()) {
                    mi.arraySize = 1;
                    mi.arrayRank = static_cast<int32_t>(f.arrayDims.size());
                }
                recSym->udtMembers.emplace_back(std::move(mi));
            }
            tab.define(std::move(recSym));
        }
    }

    // P24-04: 注册ComModule符号 (TKIND_MODULE → ActiveX DLL全局函数命名空间)
    // VBMAN.Version() 这种调用: VBMAN是工程名/模块名, Version是全局函数
    for (auto& tl : typelibParser_->cachedResults()) {
        for (auto& mod : tl->modules) {
            auto sym = std::make_unique<Symbol>(
                SymbolKind::ComModule, mod->name, Vb6Type::Object,
                SourceLocation{}, AccessLevel::Public);
            sym->isBuiltin = true;
            sym->comModuleDllPath = mod->dllPath;
            for (auto& func : mod->functions) {
                Symbol::ComMethodSig sig;
                sig.realName = func.realName;
                sig.memid = func.memid;
                sig.vtableIndex = -1;  // 模块函数无vtable
                sig.returnType = func.returnType;
                sig.isPropertyGet = false;
                sig.isPropertyPut = false;
                sig.isPropertyPutRef = false;
                for (auto& param : func.params) {
                    ParameterInfo pi;
                    pi.name = param.name;
                    pi.type = param.type;
                    pi.isByVal = (param.direction == ComParamDir::In);
                    pi.isOptional = param.isOptional;
                    pi.isRetVal = (param.direction == ComParamDir::RetVal);
                    pi.isComOut = (param.direction == ComParamDir::Out
                                || param.direction == ComParamDir::InOut
                                || param.direction == ComParamDir::RetVal);
                    pi.comTypeName = param.typeName;
                    pi.comAbiPointer = (!param.abiType.empty() && param.abiType.back() == '*');
                    sig.params.push_back(std::move(pi));
                }
                sym->W().comModuleFunctions[func.name] = std::move(sig);
            }
            // 账 #b847 (KafraDesk 簇 B): 模块级 Public Const (VAR_CONST) 也登记成裸常量符号。
            //   此前只登记 mod->functions, 漏了 mod->constants → ucShadow 裸用 COL_SYS_MASK/
            //   COL_BTNFACE/… 报 C2065。镜像枚举成员那套 (hasConstValue=true → cgen 直接折值,
            //   b818 已证不 C2065)。仅整型可折值的登记; 非整型常量 (hasConstValue=false) 留后续臂。
            for (auto& c : mod->constants) {
                if (!c.hasConstValue) continue;
                auto csym = std::make_unique<Symbol>(
                    SymbolKind::EnumMember, c.name, Vb6Type::Long,
                    SourceLocation{}, AccessLevel::Public);
                csym->isBuiltin = true;
                csym->hasConstValue = true;
                csym->constIntValue = c.constIntValue;
                csym->constType = Vb6Type::Long;
                tab.define(std::move(csym));
            }
            // 账 #b851 (KafraDesk 簇 D/A3): 带 [dllimport] 入口的模块函数 (WinSubHook.tlb 的
            //   Gdi32/Kernel32/User32 = VB6 全局 Win32 API 声明) 也登记成内置 Declare 符号:
            //   裸名 (CopyMemory/GetWindowRect/GetTickCount…) 与库名限定 (WinSubHook.CopyMemory)
            //   皆可见, 目标为 RTL DI 桩 vb6_di_<入口>; 取址/As Any/BSTR→ANSI 编组全复用现有
            //   Declare 通路。无 dllimport 入口 (普通 ActiveX DLL 模块函数) 不登记, 行为原样。
            for (auto& func : mod->functions) {
                if (!func.hasDllEntry || func.dllEntry.empty()) continue;
                std::string diTarget, diProto;
                auto fnSym = makeTypelibDllImportSymbol(func, typelibRecordCanonical, diTarget, diProto);
                if (!fnSym) continue;
                fnSym->typelibDiTarget = diTarget;
                fnSym->typelibDiProto = diProto;
                tab.define(std::move(fnSym));
            }
            tab.define(std::move(sym));
        }
    }

    // P24-04: 注册VB_GlobalNameSpace promoted函数为ComGlobalNs符号
    // GlobalNameSpace coclass (如sGlobal) 的默认接口Public方法提升为全局符号
    // 示例: VBMAN库的sGlobal._sGlobal.VBMAN() → 全局"VBMAN"函数 (SymbolKind::ComGlobalNs)
    // 代码生成: VBMAN() → vb6_ComCallObject(vb6_CreateObject(L"VBMANLIB.sGlobal"), L"VBMAN", NULL, 0)
    for (auto& tl : typelibParser_->cachedResults()) {
        for (auto& cc : tl->coclasses) {
            if (!cc->isGlobalNamespace || !cc->defaultIface) continue;
            // 只提升非标准方法 (排除 IUnknown/IDispatch 的标准方法)
            // Fix 094: 改为按名过滤, 不再"跳过前 N 个". 接口 members 是否包含
            // 标准方法取决于 TypeLib 的生成方 —— 真 VB6 生成的含(7 个),
            // C3 自产的只含业务方法. 原先假设"前 7 个是标准方法"会让 C3 自产
            // TypeLib 在 members.size() < 7 时整个循环不执行, 一个全局方法都
            // 提升不了 (实测 sGlobal._sGlobal members=1 只有 VBMAN, 于是
            // VBMAN.Version() 退化成 vb6_VBMAN_Version() → LNK2019).
            static const std::unordered_set<std::string> stdMethodNames = {
                "QueryInterface", "AddRef", "Release",
                "GetTypeInfoCount", "GetTypeInfo", "GetIDsOfNames", "Invoke"
            };
            for (size_t mi = 0; mi < cc->defaultIface->members.size(); mi++) {
                auto& member = cc->defaultIface->members[mi];
                if (stdMethodNames.count(member.realName)) continue;
                // 每个promoted方法注册为独立的ComGlobalNs符号
                auto sym = std::make_unique<Symbol>(
                    SymbolKind::ComGlobalNs, member.realName, member.returnType,
                    SourceLocation{}, AccessLevel::Public);
                sym->isBuiltin = true;
                sym->comClsidStr = cc->clsidStr;
                sym->comProgId = cc->progId;
                sym->comDefaultIfaceName = cc->defaultIfaceName;
                sym->comDefaultIfaceIid = cc->defaultIface->iidStr;
                sym->comDefaultMemberName = cc->defaultIface->defaultMemberName;
                sym->comDefaultMemberRealName = cc->defaultIface->defaultMemberRealName;
                sym->comGlobalNsMethodName = member.realName;
                // 复制方法签名
                Symbol::ComMethodSig sig;
                sig.realName = member.realName;
                sig.memid = member.memid;
                sig.vtableIndex = member.vtableIndex;
                sig.returnType = member.returnType;
                sig.isPropertyGet = (member.kind == ComMemberKind::PropertyGet);
                sig.isPropertyPut = (member.kind == ComMemberKind::PropertyPut);
                sig.isPropertyPutRef = (member.kind == ComMemberKind::PropertyPutRef);
                for (auto& param : member.params) {
                    ParameterInfo pi;
                    pi.name = param.name;
                    pi.type = param.type;
                    pi.isByVal = (param.direction == ComParamDir::In);
                    pi.isOptional = param.isOptional;
                    pi.isRetVal = (param.direction == ComParamDir::RetVal);
                    pi.isComOut = (param.direction == ComParamDir::Out
                                || param.direction == ComParamDir::InOut
                                || param.direction == ComParamDir::RetVal);
                    pi.comTypeName = param.typeName;
                    pi.comAbiPointer = (!param.abiType.empty() && param.abiType.back() == '*');
                    sig.params.push_back(std::move(pi));
                }
                insertComMethod(*sym, member.name, std::move(sig), member.kind);
                tab.define(std::move(sym));
            }
        }
    }
}

bool Driver::runSemanticAnalysis(const CompileOptions& options) {
    // ai/084a M1: 类成员访问级别预计算表 (只读, 随后随各分析器下发)
    buildMemberAccessTable();

    analyzers_.clear();
    // <vbeclipse>: 先把"工程级已有的名字"收齐，随各分析器下发。三份都必须从**已解析的
    // AST** 取，不能取符号表那份 getExternalModuleNames()：跨模块注入跑在逐模块分析之后，
    // 而隐式变量声明发生在分析当刻 —— 晚了就把 Module1.ShowForm2 这种名字挤成局部变量
    // (实测 ext_show_test C2063、test_modulemethod 恒返 0)。见 namesProjectLevel 注释。
    std::unordered_set<std::string> projModNames;
    std::unordered_set<std::string> projPubProcs;
    std::unordered_set<std::string> projPubConsts;
    // 账 #278 §B118: 第五份 = 标准模块的模块级 Public 变量名（工程级裸名可见的全局）。
    // 与前三份同源、同一时刻装配: 跨模块符号注入跑在逐模块分析之后, 等它来不及 ——
    // 分析当刻查不到就落一条假 VB3001（PhotoDemon 全工程 3693 条的主因）。
    std::unordered_set<std::string> projPubVars;
    // 账 #278 §B110: 第四份 = 工程内**窗体模块名**。VB6 里窗体名在裸名位就是它的默认实例
    // （`Unload TmForm2` / `Set f = TmForm2`），发码侧 `cgen_expr_ident_symbol.inc` 一直在答
    // `vb6_form_hwnd_TmForm2()`；语义层认不得 ⇒ 那条合法写法多配一条 VB3001（宽松模块里还会
    // 落成一枚隐式 Variant 局部）。名单与发码侧同源：都走 collectFormModuleNames()。
    std::unordered_set<std::string> projFormNames = collectFormModuleNames();
    for (auto& module : modules_) {
        if (!module) continue;
        projModNames.insert(Symbol::toLower(module->moduleName));
        // 只有标准模块的 Public 过程能被别处按**裸名**点到 (类/窗体的公开成员必须经
        // 实例名), 所以第二份只收 .bas 模块。
        if (module->isClassModule || module->isFormModule) continue;
        // 包边界：本模块所在的包若在 manifest 里屏蔽了某些名字，这些名字不进工程级名单。
        // 那份 manifest 规则的唯一权威是 packageBlockedNames_ —— 这里只"问一次"，点名的
        // 三个分支（变量 / 常量 / 过程）共用同一份答案，不许各自再抄一遍
        // (scripts/check_project_const_visibility.ps1 的 S3 钉的就是"全仓只有一处问")。
        const std::map<std::string, std::string>* blockedForModule = nullptr;
        if (!module->packageName.empty()) {
            auto pit = packageBlockedNames_.find(Symbol::toLower(module->packageName));
            if (pit != packageBlockedNames_.end()) blockedForModule = &pit->second;
        }
        for (auto& d : module->declarations) {
            if (!d) continue;
            // 账 #278 (§B106): 同一格还漏了**模块级 Public Const / Public Enum 成员**。
            // VB6 里它们与 Public 过程一样是工程级裸名可见 (类模块/窗体里 VB6 本人不许
            // Public Const, 所以仍只收标准模块)。发码侧早就把它们折成字面量了 —— 缺的只是
            // 语义层"这名字工程里有"这一问, 缺了它就要在 Option Explicit 下多配一条 VB3001,
            // 而在宽松模式下更实: 会被登记成一枚隐式 Variant 局部 (把常量吃掉)。
            if (d->kind == ASTNodeKind::ConstDecl) {
                auto& c = static_cast<ConstDecl&>(*d);
                if (c.access == AccessLevel::Public && !c.name.empty()) {
                    projPubConsts.insert(Symbol::toLower(c.name));
                }
                continue;
            }
            if (d->kind == ASTNodeKind::EnumDecl) {
                auto& e = static_cast<EnumDecl&>(*d);
                if (e.access == AccessLevel::Public) {
                    for (auto& m : e.members) {
                        if (m && !m->name.empty()) {
                            projPubConsts.insert(Symbol::toLower(m->name));
                        }
                    }
                }
                continue;
            }
            // 账 #278 §B118: 模块级 **Public 变量**。VB6 里标准模块的 Public 变量与 Public
            // 过程/常量同格 —— 裸名位就是它的合法位置（工程级全局）。缺这一档的后果与 §B106
            // 同一对，但更脏: Option Explicit 下每个跨模块引用配一条假 VB3001（PhotoDemon 里
            // g_Language 1266 条、workingDIB 691 条… 合计 3693），宽松模式下更实 —— 名字被
            // 登记成一枚隐式 Variant 局部，把全局吃掉。
            // 只收 Public（Private 不跨模块；标准模块里的 Friend VB6 本来就不认，不收；
            // 类/窗体模块的 Public 变量是实例成员，得经对象名访问，不是工程级裸名 —— 那段
            // 循环在 isClassModule/isFormModule 处已经 continue 掉了）。
            if (d->kind == ASTNodeKind::VariableDecl) {
                auto& v = static_cast<VariableDecl&>(*d);
                if (v.access == AccessLevel::Public && !v.name.empty()) {
                    const std::string lk = Symbol::toLower(v.name);
                    if (!blockedForModule || !blockedForModule->count(lk)) projPubVars.insert(lk);
                }
                continue;
            }
            std::string nm;
            AccessLevel acc = AccessLevel::Private;
            switch (d->kind) {
                case ASTNodeKind::SubDecl: {
                    auto& s = static_cast<SubDecl&>(*d); nm = s.name; acc = s.access; break;
                }
                case ASTNodeKind::FunctionDecl: {
                    auto& s = static_cast<FunctionDecl&>(*d); nm = s.name; acc = s.access; break;
                }
                case ASTNodeKind::PropertyDecl: {
                    auto& s = static_cast<PropertyDecl&>(*d); nm = s.name; acc = s.access; break;
                }
                case ASTNodeKind::DeclareDecl: {
                    // 账 #b851 (KafraDesk 簇 C): 标准模块的 Public Declare (modAPI.bas 的
                    //   `Public Declare Sub ReleaseCapture Lib "user32" ()`) 也是工程级可见名。
                    //   此前只收 Sub/Function/PropertyDecl → 无 Option Explicit 的窗体
                    //   (frmAbout/frmNewTrunk) 把裸调用 `ReleaseCapture` 当成未声明隐式
                    //   Variant (`vb6_VARIANT ReleaseCapture; ReleaseCapture();` → C2063)。
                    auto& s = static_cast<DeclareDecl&>(*d); nm = s.name; acc = s.access; break;
                }
                default: continue;
            }
            // 账 #278 §B117: 这一档以前只认 Public。VB6 里标准模块的 Friend 过程**就是
            // 工程级可见** (types.hpp 那句 "VB6无此关键字" 是错的: parser 认、发码认,
            // 兄弟模块按裸名调它一直发得出 `vb6_<模块>_<过程>()`)。缺这一问的两种后果与
            // §B106 同一对: Option Explicit 下一条假 VB3001 (探针 .build/b176_fr), 而**宽松
            // 模块里更实** —— 那枚名字落成一枚隐式 Variant 局部, 调用发成 `SecretSub();`
            // ⇒ error C2063「不是一个函数」, 整个工程编不过 (探针 .build/b182_loose)。
            // 放行**不许吃掉包边界**: 语料里 friend_bad.vbp 钉的就是 VB7006「is not exported
            // by package」(那枚包 manifest 写 Friend=False)。所以这一支不去抄一遍 manifest
            // 规则, 只问那份现成的权威 packageBlockedNames_ —— 它已经按 manifest 算好了
            // 「哪些名字对本工程消费方屏蔽」, 屏蔽名单里的名字不进工程级名单, 答案只有一处。
            if (!nm.empty() &&
                (acc == AccessLevel::Public || acc == AccessLevel::Friend)) {
                const std::string lk = Symbol::toLower(nm);
                if (!blockedForModule || !blockedForModule->count(lk)) projPubProcs.insert(lk);
            }
        }
    }
    // P6.3 (共享化): 类型库符号只造一份, 且必须早于逐模块分析 —— 与共享化之前
    // 同一时刻 (每个模块的 analyzer 在 analyze() 之前都能查到它们)。
    buildSharedTypelibSymbols();

    // 内建符号 (常量/函数/内置对象) 全工程只造一份, 各模块按
    // 模块本地 → builtinTable_ → typelibTable_ 的共享链只读回退。
    builtinTable_ = std::make_unique<SymbolTable>(*diag_);
    builtinTable_->moduleScope()->setBuiltinLayer(true);
    if (typelibTable_) {
        builtinTable_->setSharedScope(typelibTable_->moduleScope());
    }
    registerVb6Builtins(*builtinTable_);

    // 工程级 5 张名字表全工程共享一份 (shared_ptr); 旧实现每模块按值传参各深拷一份。
    auto spProjModNames = std::make_shared<const std::unordered_set<std::string>>(std::move(projModNames));
    auto spProjPubProcs = std::make_shared<const std::unordered_set<std::string>>(std::move(projPubProcs));
    auto spProjPubConsts = std::make_shared<const std::unordered_set<std::string>>(std::move(projPubConsts));
    auto spProjPubVars = std::make_shared<const std::unordered_set<std::string>>(std::move(projPubVars));
    auto spProjFormNames = std::make_shared<const std::unordered_set<std::string>>(std::move(projFormNames));
    for (auto& module : modules_) {
        auto analyzer = std::make_unique<SemanticAnalyzer>(*diag_, options.verbose);
        // <vbeclipse>: 工程级名字表 (见上面两份的注释)
        analyzer->setProjectModuleNames(spProjModNames);
        analyzer->setProjectPublicProcNames(spProjPubProcs);
        analyzer->setProjectPublicConstNames(spProjPubConsts);
        analyzer->setProjectPublicVarNames(spProjPubVars);
        // 账 #278 §B110: 第四份 = 工程内窗体模块名（裸名位 = VB6 的默认实例引用）
        analyzer->setProjectFormNames(spProjFormNames);
        // 泛型 (tB, G3): 调用点推断需要模板只读视图 (runGenericsPrepass 已构建)
        analyzer->setGenericRegistry(&genView_);
        // Interface 契约 (tB, B02): stage 2.7 建好的只读登记表
        analyzer->setInterfaceRegistry(&ifaces_);
        // 账 #305 第48刀: 免注册 typelib 接口名 → Implements 命中即消 VB3044 (不进 ifaceReg_)
        analyzer->setTypelibIfaceNames(&typelibIfaceNames_);
        // 委托式实现 (tB, B10): stage 2.7 Pass D 建好的裁决表 (整份契约转交给持有字段)
        analyzer->setViaRegistry(&vias_);
        // 类继承 (tB, B07b): stage 2.8 建好的只读链登记表 (裸名继承成员判定)
        analyzer->setClassChainRegistry(&classes_);
        // ai/084a M1/M2: 成员访问级别表 (Private 越界裁决的数据源)
        analyzer->setMemberAccessTable(&memberAccessTable_);
        // ai/084c: Class_Initialize 形参个数表 (New Cls(args) 元数校验)
        analyzer->setCtorParamCounts(ctorParamCounts_);

        // ai/023 S03: 包导出边界屏蔽表 (预计算, driver_compile 填)。
        // 本模块消费"其他包"时, 那些包的被屏蔽成员名在本模块查无此名的瞬间
        // 报 VB7006 —— 必须在分析器创建时就位 (无实参裸调用不走 deferred 通路)。
        {
            const std::string& ownPkg = module->packageName;
            std::map<std::string, std::string> blocked;
            for (const auto& [pkg, names] : packageBlockedNames_) {
                if (pkg == ownPkg) continue;
                blocked.insert(names.begin(), names.end());
            }
            if (!blocked.empty()) analyzer->setBlockedPackageNames(std::move(blocked));

            // ai/023 S04: 非导出包类名 (同样排除自己的包)
            std::map<std::string, std::string> blockedCls;
            for (const auto& [pkg, names] : packageBlockedClasses_) {
                if (pkg == ownPkg) continue;
                blockedCls.insert(names.begin(), names.end());
            }
            if (!blockedCls.empty()) analyzer->setBlockedPackageClasses(std::move(blockedCls));
        }

        // P6.3 (共享化): 内建/类型库符号只造一份, 本模块以非拥有只读回退方式共享
        // (链路: 模块本地 → builtinTable_ → typelibTable_)。本地符号永远优先命中
        // (Scope::lookupLocal 的"本地→共享"顺序), 模块内同名遮蔽语义不变。
        if (builtinTable_) {
            analyzer->symbolTable().setSharedScope(builtinTable_->moduleScope());
            analyzer->setSkipBuiltinRegistration(true);
        } else if (typelibTable_) {
            analyzer->symbolTable().setSharedScope(typelibTable_->moduleScope());
        }
        // P7.5: 注册窗体控件名为符号 (否则语义分析报"未声明的标识符")
        auto frmIt = frmFiles_.find(module->moduleName);
        if (frmIt != frmFiles_.end()) {
            const auto& frmDesc = frmIt->second.form;
            // 注册窗体名本身 (Form1.Caption 访问)
            // Fix 110: 仅 .frm 需要 — .ctl/.pag 的模块名已经是 Class 符号,
            // 再定义为 Object 变量会把类符号覆盖掉 (Dim x As New ucChartArea
            // 随之退化为 Object/void*, 方法调用全部变成 COM 晚绑定).
            if (module->isFormModule) {
                auto sym = std::make_unique<Symbol>(
                    SymbolKind::Variable, module->moduleName, Vb6Type::Object,
                    SourceLocation{}, AccessLevel::Public);
                sym->isBuiltin = true;
                analyzer->symbolTable().define(std::move(sym));
            }
            // 注册控件名 (去重: 控件数组只注册一次)
            // Fix 110: 递归注册嵌套控件 (Frame 内的子控件也要注册).
            std::unordered_set<std::string> registeredCtrls;
            std::function<void(const FrmControl&)> registerCtrlsRec =
                [&](const FrmControl& ctrl) {
                    std::string ctrlLower = ctrl.controlName;
                    for (auto& c : ctrlLower) c = static_cast<char>(std::tolower(static_cast<unsigned char>(c)));
                    if (!ctrlLower.empty() && registeredCtrls.insert(ctrlLower).second) {
                        // Fix 110: 已存在的同名类型符号 (工程类/UDT/COM 类, 如
                        // PropertyPage 上的 LabelPlus1 与工程类同名) 不覆盖 —
                        // 否则类符号被 Object 变量顶掉, 方法调用退化为 COM 晚绑定.
                        Symbol* exist = analyzer->symbolTable().lookupModule(ctrl.controlName);
                        const bool isTypeSym = exist &&
                            (exist->kind == SymbolKind::Class ||
                             exist->kind == SymbolKind::UserDefinedType ||
                             exist->kind == SymbolKind::EnumType ||
                             exist->kind == SymbolKind::ComClass ||
                             exist->kind == SymbolKind::ComInterface);
                        if (!isTypeSym) {
                            auto sym = std::make_unique<Symbol>(
                                SymbolKind::Variable, ctrl.controlName, Vb6Type::Object,
                                SourceLocation{}, AccessLevel::Public);
                            sym->isBuiltin = true;
                            analyzer->symbolTable().define(std::move(sym));
                        }
                    }
                    for (const auto& child : ctrl.children) registerCtrlsRec(child);
                };
            for (const auto& ctrl : frmDesc.formControl.children) {
                registerCtrlsRec(ctrl);
            }
        }

        // Fix 047: Pre-register Public Enum and UDT types from all other modules
        // so that parameter types like "As UcsAsyncSocketEventMaskEnum" resolve
        // to Long/UserDefinedType during Pass 1 (before runCrossModuleResolution).
        // Without this, cross-module Enum/UDT parameter types are resolved as Variant,
        // causing false-positive vb6_VariantFromValue() wrapping at call sites → C2440.
        //
        // 2026-12 性能: 只预注册本模块源码真正出现过的类型/枚举成员名。旧实现把全工程
        // 243 个 Enum × ~2279 个成员 + UDT 逐模块各造一份 (PhotoDemon ~140 万个 Symbol),
        // 是 11GB 峰值的大头。名字按原始源码词法扫描 (含注释/方括号名) 保守收集。
        std::unordered_set<std::string> refNames;
        const bool filterRefs = collectModuleReferenceNames(*module, refNames);
        auto refHas = [&](const std::string& lower) -> bool {
            if (!filterRefs) return true;
            if (refNames.count(lower)) return true;
            if (lower.size() >= 2 && lower.front() == '['
                && lower.back() == ']') {
                return refNames.count(lower.substr(1, lower.size() - 2)) != 0;
            }
            return false;
        };
        for (auto& otherModule : modules_) {
            if (otherModule.get() == module.get()) continue;
            // 泛型模板类 (G4): 本体声明不外泄 (特化副本另有扁名, 各自正常预注册)
            if (!otherModule->classTypeParams.empty()) continue;
            for (auto& decl : otherModule->declarations) {
                if (decl->kind == ASTNodeKind::EnumDecl) {
                    auto& enumDecl = static_cast<EnumDecl&>(*decl);
                    // AccessLevel::Default == Public, so all non-Private enums are public
                    if (enumDecl.access != AccessLevel::Private) {
                        std::string lower = Symbol::toLower(enumDecl.name);
                        // 枚举类型名即使未在本模块源码出现, 也可能经函数返回/形参类型
                        // 间接用到 (cgen 需要类型符号), 始终预注册; 只过滤成员。
                        // 只判本地模块作用域是否已有同名类型 —— lookupModule 会回退共享层，
                        // 若内建类型库恰好有同名枚举（如 PictureAlignment），会把工程 Public Enum
                        // 误判为已存在而不预注册，消费模块里该类型落成 void*。
                        bool hasLocalEnum = false;
                        if (auto* ms = analyzer->symbolTable().moduleScope()) {
                            const auto& syms = ms->symbols();
                            auto itB = syms.find(lower);
                            if (itB != syms.end() && itB->second && itB->second->kind == SymbolKind::EnumType) hasLocalEnum = true;
                            auto itT = syms.find(lower + "$ty");
                            if (itT != syms.end() && itT->second && itT->second->kind == SymbolKind::EnumType) hasLocalEnum = true;
                        }
                        if (!hasLocalEnum) {
                            auto sym = std::make_unique<Symbol>(
                                SymbolKind::EnumType, enumDecl.name,
                                Vb6Type::Long, enumDecl.loc, AccessLevel::Public
                            );
                            sym->isExternal = true;
                            sym->sourceModule = otherModule->moduleName;
                            analyzer->symbolTable().defineExternal(std::move(sym));
                        }
                        // Fix 197: 预注册枚举成员常量 — Optional 参数默认值 `= ucsSfdAll`
                        // 经 evalOptionalDefault 查符号表发生在 Pass 1 期间, 而
                        // runCrossModuleResolution 在其后才注入跨模块枚举成员, 不预注册
                        // 则默认值回退类型零值 0 (vbman cTlsSocket.Create 的
                        // EventMask=0 → WSAAsyncSelect 注销通知 → 永不 accept 实证).
                        int64_t nextValue = 0;
                        // 账 #612: 定义模块里的 `Private Const` 这时还没进符号表 (预注册在 Pass 1
                        // 之前), 先扫成一张小常量表再求枚举成员值; 否则
                        // `FullRowSelect = LVS_EX_FULLROWSELECT` 求值失败 → 回落成声明序号 1,
                        // 跨模块引用就把 LVS_EX_GRIDLINES(1) 当成 FullRowSelect 用了。
                        std::map<std::string, int64_t> localConsts;
                        for (auto& d2 : otherModule->declarations) {
                            if (d2->kind != ASTNodeKind::ConstDecl) continue;
                            auto& c2 = static_cast<ConstDecl&>(*d2);
                            int64_t cv = 0;
                            if (c2.value && SemanticAnalyzer::evalEnumConstIntForDriver(
                                    c2.value.get(), cv)) {
                                localConsts[Symbol::toLower(c2.name)] = cv;
                            }
                        }
                        for (auto& member : enumDecl.members) {
                            std::string mLower = Symbol::toLower(member->name);
                            // 值始终按声明序求值 (跨模块被引用成员的值依赖前面未引用成员)
                            int64_t evaluated = 0;
                            if (member->value
                                && SemanticAnalyzer::evalEnumConstIntForDriver(
                                       member->value.get(), evaluated, &analyzer->symbolTable(),
                                       &localConsts)) {
                                nextValue = evaluated;
                            }
                            const int64_t memberValue = nextValue;
                            nextValue++;
                            // 方括号转义名与裸名同值同物 (同 semantic_analyzer_decl_type.cpp 那处):
                            // 跨模块裸名引用 `sGoogle` 必须能解析, 否则退化为隐式 Variant 变量。
                            const std::string rawName = member->name;
                            const bool bracketedName = rawName.size() >= 2
                                && rawName.front() == '[' && rawName.back() == ']';
                            const std::string plainName = bracketedName
                                ? rawName.substr(1, rawName.size() - 2) : std::string();
                            const bool needMember = refHas(mLower);
                            const bool needAlias = bracketedName
                                && refHas(Symbol::toLower(plainName));
                            if (!needMember && !needAlias) continue;
                            if (needMember
                                && !analyzer->symbolTable().lookupModule(mLower)) {
                                auto msym = std::make_unique<Symbol>(
                                    SymbolKind::EnumMember, member->name,
                                    Vb6Type::Long, member->loc, AccessLevel::Public
                                );
                                msym->isExternal = true;
                                msym->sourceModule = otherModule->moduleName;
                                msym->hasConstValue = true;
                                msym->constType = Vb6Type::Long;
                                msym->constIntValue = memberValue;
                                analyzer->symbolTable().defineExternal(std::move(msym));
                            }
                            if (needAlias) {
                                const std::string plainLower = Symbol::toLower(plainName);
                                if (!analyzer->symbolTable().lookupModule(plainLower)) {
                                    auto alias = std::make_unique<Symbol>(
                                        SymbolKind::EnumMember, plainName,
                                        Vb6Type::Long, member->loc, AccessLevel::Public
                                    );
                                    alias->isExternal = true;
                                    alias->sourceModule = otherModule->moduleName;
                                    alias->hasConstValue = true;
                                    alias->constType = Vb6Type::Long;
                                    alias->constIntValue = memberValue;
                                    analyzer->symbolTable().defineExternal(std::move(alias));
                                }
                            }
                        }
                    }
                } else if (decl->kind == ASTNodeKind::TypeDecl) {
                    auto& typeDecl = static_cast<TypeDecl&>(*decl);
                    // 泛型模板 (tB, G2): 不预注册 (泛型器已把特化副本注入声明表,
                    // 预注册走的就是这条 AST 扫描, 特化副本 typeParams 为空自然通过)
                    if (typeDecl.typeParams.empty() &&
                        typeDecl.access != AccessLevel::Private) {
                        std::string lower = Symbol::toLower(typeDecl.name);
                        // UDT 同理始终预注册占位 (成员表由 crossmod 回填), 否则未直写
                        // 类型名的消费模块 (方法返回 UDT 链式访问 `.Left`) 会拿到空结构体。
                        bool hasLocalUd = false;
                        if (auto* ms = analyzer->symbolTable().moduleScope()) {
                            const auto& syms = ms->symbols();
                            auto itB = syms.find(lower);
                            if (itB != syms.end() && itB->second && itB->second->kind == SymbolKind::UserDefinedType) hasLocalUd = true;
                            auto itT = syms.find(lower + "$ty");
                            if (itT != syms.end() && itT->second && itT->second->kind == SymbolKind::UserDefinedType) hasLocalUd = true;
                        }
                        if (!hasLocalUd) {
                            auto sym = std::make_unique<Symbol>(
                                SymbolKind::UserDefinedType, typeDecl.name,
                                Vb6Type::UserDefinedType, typeDecl.loc, AccessLevel::Public
                            );
                            sym->isExternal = true;
                            sym->sourceModule = otherModule->moduleName;
                            analyzer->symbolTable().defineExternal(std::move(sym));
                        }
                    }
                }
            }
        }

        // b877: 预注册其他标准模块导出的 Public 模块级数组变量，必须在 analyze()
        // 的 Pass 2 之前完成：ReDim 裸名在消费模块里若查不到全局数组，会被语义层
        // 误判为过程级隐式数组并遮蔽定义模块的全局数组（CompositionNodes 的
        // project_read -> ReDim node(...) 遮蔽 moduleGraph.node 后 view_scale 访问
        // 全局 NULL 数组抛错误 9）。类型预注册循环已在上方完成，此处可解析 UDT 元素类型。
        std::unordered_set<std::string> localDeclNames;
        for (auto& decl : module->declarations) {
            switch (decl->kind) {
                case ASTNodeKind::VariableDecl:
                    localDeclNames.insert(Symbol::toLower(static_cast<VariableDecl&>(*decl).name));
                    break;
                case ASTNodeKind::ConstDecl:
                    localDeclNames.insert(Symbol::toLower(static_cast<ConstDecl&>(*decl).name));
                    break;
                case ASTNodeKind::SubDecl:
                    localDeclNames.insert(Symbol::toLower(static_cast<SubDecl&>(*decl).name));
                    break;
                case ASTNodeKind::FunctionDecl:
                    localDeclNames.insert(Symbol::toLower(static_cast<FunctionDecl&>(*decl).name));
                    break;
                case ASTNodeKind::PropertyDecl:
                    localDeclNames.insert(Symbol::toLower(static_cast<PropertyDecl&>(*decl).name));
                    break;
                case ASTNodeKind::DeclareDecl:
                    localDeclNames.insert(Symbol::toLower(static_cast<DeclareDecl&>(*decl).name));
                    break;
                default:
                    break;
            }
        }
        for (auto& otherModule : modules_) {
            if (otherModule.get() == module.get()) continue;
            if (otherModule->isClassModule || otherModule->isFormModule) continue;
            if (!otherModule->classTypeParams.empty()) continue;
            for (auto& decl : otherModule->declarations) {
                if (decl->kind != ASTNodeKind::VariableDecl) continue;
                auto& varDecl = static_cast<VariableDecl&>(*decl);
                if (varDecl.access == AccessLevel::Private) continue;
                if (varDecl.dimensions.empty() && !varDecl.isDynamicArray) continue;
                const std::string lower = Symbol::toLower(varDecl.name);
                if (localDeclNames.count(lower)) continue;
                if (!refHas(lower)) continue;
                analyzer->preRegisterExternalPublicArray(varDecl, otherModule->moduleName);
            }
        }

        bool ok = analyzer->analyze(*module);

        if (options.dumpSymbols) {
            analyzer->dumpSymbols(std::cout);
        }

        if (!ok) return false;
        analyzers_.push_back(std::move(analyzer));
    }
    return !diag_->hasErrors();
}

// ai/084a M1: 扫全部类模块的 AST 声明建成员访问级别表。与语义层 pass-1 的
// memberAccessLevels 回填 (semantic_analyzer.cpp:42-163) 同一套 precedence:
// Property Get 总是覆盖; Let/Set 仅在键不存在或现有也是 Let/Set 时写入。
// 泛型模板类与语义层同口径跳过 (本体声明不外泄, 特化副本走完整管线自建)。
void Driver::buildMemberAccessTable() {
    memberAccessTable_.clear();
    ctorParamCounts_.clear();
    for (const auto& module : modules_) {
        if (!module || !module->isClassModule) continue;
        if (!module->classTypeParams.empty()) continue;  // 泛型模板 (G4): 与 analyze() 同口径
        const std::string clsLower = Symbol::toLower(module->moduleName);
        auto& members = memberAccessTable_[clsLower];
        // ai/084c: Class_Initialize 形参个数 (带参构造 New Cls(args) 的元数校验源)
        int ctorN = 0;
        for (const auto& decl : module->declarations) {
            if (decl && decl->kind == ASTNodeKind::SubDecl) {
                auto& s = static_cast<SubDecl&>(*decl);
                if (s.name == "Class_Initialize") { ctorN = (int)s.params.size(); break; }
            }
        }
        ctorParamCounts_[clsLower] = ctorN;
        // ai/084a M3: 定义包归属 + Friend 豁免位 (packageExportInfos_ 在 stage 0 已填)
        const std::string pkgLower = Symbol::toLower(module->packageName);
        bool pkgFriendOpen = false;
        if (!pkgLower.empty()) {
            auto pit = packageExportInfos_.find(pkgLower);
            if (pit != packageExportInfos_.end()) pkgFriendOpen = pit->second.friendVisible;
        }
        std::map<std::string, ProcKind> procKindOf;  // 复刻 memberProcKinds 的 wins 判定
        for (const auto& decl : module->declarations) {
            if (!decl) continue;
            switch (decl->kind) {
                case ASTNodeKind::VariableDecl: {
                    auto& v = static_cast<VariableDecl&>(*decl);
                    members[Symbol::toLower(v.name)] =
                        { v.access, clsLower, true, pkgLower, pkgFriendOpen };
                    break;
                }
                case ASTNodeKind::SubDecl: {
                    auto& s = static_cast<SubDecl&>(*decl);
                    members[Symbol::toLower(s.name)] = { s.access, clsLower, false, pkgLower, pkgFriendOpen };
                    procKindOf[Symbol::toLower(s.name)] = ProcKind::Sub;
                    break;
                }
                case ASTNodeKind::FunctionDecl: {
                    auto& f = static_cast<FunctionDecl&>(*decl);
                    members[Symbol::toLower(f.name)] = { f.access, clsLower, false, pkgLower, pkgFriendOpen };
                    procKindOf[Symbol::toLower(f.name)] = ProcKind::Function;
                    break;
                }
                case ASTNodeKind::PropertyDecl: {
                    auto& p = static_cast<PropertyDecl&>(*decl);
                    std::string lower = Symbol::toLower(p.name);
                    auto it = procKindOf.find(lower);
                    bool wins = false;
                    if (p.propKind == ProcKind::PropertyGet) {
                        wins = true;
                    } else if (p.propKind == ProcKind::PropertyLet) {
                        wins = (it == procKindOf.end()
                                || it->second == ProcKind::PropertyLet
                                || it->second == ProcKind::PropertySet);
                    } else if (p.propKind == ProcKind::PropertySet) {
                        wins = (it == procKindOf.end()
                                || it->second == ProcKind::PropertySet);
                    }
                    if (wins) {
                        members[lower] = { p.access, clsLower, false, pkgLower, pkgFriendOpen };
                        procKindOf[lower] = p.propKind;
                    }
                    break;
                }
                case ASTNodeKind::EventDecl: {
                    auto& e = static_cast<EventDecl&>(*decl);
                    members[Symbol::toLower(e.name)] = { e.access, clsLower, false, pkgLower, pkgFriendOpen };
                    break;
                }
                default:
                    break;
            }
        }
    }
}

} // namespace vb6c3
