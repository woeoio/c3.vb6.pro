// driver_crossmod.cpp - C3 编译器驱动: 跨模块符号链接
// 2026-09-17 从 src/driver/driver.cpp 纯搬移（逐行未改）：
//   原第 1192~1195 行
//   原第 1250~1397 行

#include "driver/driver.hpp"
#include "common/diagnostics.hpp"
#include "ast/ast.hpp"
#include "ast/ast_visitor.hpp"
#include "semantics/semantic_analyzer.hpp"
#include "semantics/interface_sig.hpp"   // tB Inherits B09b: ifaceLower (类链键口径)
#include <iostream>
#include <unordered_map>
#include <unordered_set>

namespace vb6c3 {

// === 阶段3.5a: 被 AddressOf 取址的过程 = Win32/COM 回调 (账 #184) ===
// 扫每个模块的 AST, 把**未绑定委托类型**的 AddressOf 目标解析到定义模块, 在定义
// 模块的符号与所有引用它的模块里一起置 Symbol::addressOfCallback。cgen 见到标记
// 就在定义模块另发一枚 __stdcall 转发桩, AddressOf 站点取桩地址而非本体地址。
// 口径放在这里而不是语义层: 目标可能定义在别的模块, 必须等 stage 3.5 把
// isExternal/sourceModule 灌完才认得出归属。
namespace {
class AddressOfCollector : public ASTVisitor {
public:
    std::vector<std::string> names;   // 原样 VB 名, 可能带 `Mod.` 前缀
    void visit(AddressOfExpr& node) override {
        // 委托形 (绑定了 Delegate 类型) 已有按委托约定生成的桩, 不动它。
        if (node.delegateTypeName.empty()) names.push_back(node.funcName);
    }
    // b718: **模块限定**的 AddressOf (`AddressOf VBHacks.StandInEnumChildWndProc`)
    // 在 AST 里不是单个 AddressOfExpr —— 解析器 parseAddressOfExpr 只吃一个名字
    // token, 于是 `Mod.Proc` 被拆成 AddressOfExpr("Mod") + 外层
    // MemberAccessExpr("Proc") (发码侧 Fix 086 在 cgen_expr_member_precheck.inc
    // 把它重组回真正的函数指针)。
    // 旧收集器只看 AddressOfExpr.funcName ⇒ 拿到的是**模块名**, 解析不出过程
    // ⇒ 目标符号的 addressOfCallback 从不置位 ⇒ addressOfTargetCName 回落
    // **裸 cdecl 本体**, 而 OS/COM 按 __stdcall 回调 ⇒ 被调方不清栈, 调用方
    // 以为清了 ⇒ 每次回调残留实参字节, 栈错位累积 ⇒ 崩溃。
    // PhotoDemon 现场: pdVisualThemes.HandleFormWMShowWindow 只在 wParam=0
    // (窗口隐藏) 时 EnumChildWindows(..., AddressOf VBHacks.StandInEnumChildWndProc, ...)
    // ⇒ 启动期 SetParent 派发 WM_SHOWWINDOW 时崩在 comctl32 (AV)。
    // ⚠ 这一类**只有 x86 可观测** (x64 单一约定), 所以 x64 夹具永远看不见它。
    // 判据与发码侧 Fix 086 同形: object 是 AddressOfExpr 的成员访问。
    void visit(MemberAccessExpr& node) override {
        if (!node.object || node.object->kind != ASTNodeKind::AddressOfExpr) return;
        auto& ao = static_cast<AddressOfExpr&>(*node.object);
        if (!ao.delegateTypeName.empty()) return;   // 委托形另有桩, 同上
        // 还原成 `Mod.Proc`, 与下面 qualified 那一路同一套解析。
        names.push_back(ao.funcName + "." + node.memberName);
    }
};
} // namespace

void Driver::markAddressOfCallbacks() {
    // 注: marked 数的是**符号副本** (内层那圈对每个模块的符号表各 +1: 定义模块一份 +
    // 每个引用模块的外部副本一份), 不是过程个数 —— 2026-10-05 实测 VBFlexGridDemo:
    // 源码里去重后有 37 个 AddressOf 目标名, 这一行报 49。留着当"这条路走没走"的信号
    // 足够; 精确去重 (按过程名归并再报数) 记进台账 §C, 下轮有别的源码刀时顺手改。
    size_t marked = 0;
    for (size_t i = 0; i < modules_.size(); i++) {
        if (!modules_[i] || i >= analyzers_.size() || !analyzers_[i]) continue;
        AddressOfCollector col;
        traverseAST(*modules_[i], col);
        for (const std::string& raw : col.names) {
            std::string mod = raw, fn = raw;
            size_t dot = fn.find('.');
            bool qualified = (dot != std::string::npos);
            if (qualified) { mod = raw.substr(0, dot); fn = raw.substr(dot + 1); }

            // 归属模块: 显式前缀 > 跨模块注入的 sourceModule > 本模块
            size_t defIdx = i;
            std::string defModLower;
            // 过程符号可能在模块作用域, 也可能只有全局作用 (单模块工程就是这个形状)
            // —— 与 visit(AddressOfExpr) 那一路用同一套两段查找。
            SymbolTable& ownTab = analyzers_[i]->symbolTable();
            Symbol* own = ownTab.lookupModule(fn);
            if (!own) own = ownTab.lookup(fn);
            if (own && own->isExternal && !own->sourceModule.empty())
                defModLower = Symbol::toLower(own->sourceModule);
            if (qualified) defModLower = Symbol::toLower(mod);

            for (size_t k = 0; k < modules_.size(); k++) {
                if (modules_[k] && Symbol::toLower(modules_[k]->moduleName) == defModLower)
                    defIdx = k;
            }
            Module* dm = modules_[defIdx].get();
            // 只接**标准模块**的过程: 类/窗体成员的本体签名多一个 me, 桩造不出
            // "OS 传 me" 那一步 ⇒ 维持原样 (取本体地址), 另账处理。
            if (!dm || dm->isClassModule || dm->isFormModule) continue;

            // 定义模块那份 + 名字与模块都对得上的外部副本一起置位
            for (size_t j = 0; j < analyzers_.size(); j++) {
                if (!analyzers_[j]) continue;
                SymbolTable& jt = analyzers_[j]->symbolTable();
                Symbol* s = jt.lookupModule(fn);
                if (!s) s = jt.lookup(fn);      // 同 visit(AddressOfExpr) 的两段查找
                if (!s) continue;
                if (j != defIdx &&
                    !(s->isExternal && Symbol::toLower(s->sourceModule) ==
                      Symbol::toLower(dm->moduleName)))
                    continue;
                if (s->kind != SymbolKind::Sub && s->kind != SymbolKind::Function) continue;
                // 只有**真变体**的 C 名带 _ov 指纹后缀 (与 visit(AddressOfExpr) 算出的名字
                // 不同源) ⇒ 本刀不接; 单签名的 overloadFp 是算出来的指纹, 不入此列。
                if (s->isOverloadVariant) continue;
                if (!s->addressOfCallback) { s->addressOfCallback = true; marked++; }
            }
        }
    }
    if (marked) {
        std::cerr << "C3: AddressOf callback procs: " << marked
                  << " (__stdcall thunks emitted; only x86 observes the convention)"
                  << std::endl;
    }
}


// === 跨模块符号链接 ===
// 遍历每个模块的符号表，查找未定义的标识符，在其他模块的Public符号中查找匹配
// 为匹配到的符号注入 isExternal=true + sourceModule 的外部符号

namespace {

// Fix <vbeclipse> rev17: 在模块作用域里找**本模块自有**的同名符号, 跳过跨模块注入
// 进来的外部副本 (`isExternal`)。键优先级照抄 Scope::lookupLocal:
// 裸键 → $pg → $pl → $ps → $ty (逐个试, 因为裸键可能被外部副本占着而本地成员在 $pg)。
//
// 用途: driver_crossmod 的**类符号**注入守卫。"本地已有定义"只应指本模块自己的定义:
//   · ucSplitBar.ctl 的 `Public Property Get Folder()` 是本地成员 → 必须挡住
//     `Class Folder` 注入。BASE 之所以正确纯属巧合: SymbolTable::define 在注册该成员时
//     会把内建同名 ComClass 从裸键上删掉 (symbol_table.cpp 的 "用户符号覆盖内置符号"),
//     裸键因此空出来, 名字级 lookupModule 便落到了 $pg 上的本地属性 → 判"已有定义"。
//     裸名 `Folder` 在 ucSplitBar 里必须解析成**本类的同名属性**
//     (`vb6_ucSplitBar_prop_get_Folder((void*)me)`), 一旦让 `Class Folder` 占了裸键,
//     生成的就是静态调用 + Empty 接收者 → C2440 (无法从 vb6_VARIANT 转换为
//     vb6_cls_Folder*)。
//   · 而 View.cls 的 `Property Get View` 经注入铺到**消费**模块的是外部副本,
//     它不能把 `Class View` 挡在门外 —— 否则这个类在任何模块里都不存在
//     (--dump-symbols: `Class View` 0 次, 其它 14 个工程类各 1 次)。
const Symbol* lookupOwnModuleSymbol(const SymbolTable& symTab, const std::string& name) {
    if (!symTab.moduleScope()) return nullptr;
    const std::string lower = Symbol::toLower(name);
    static const char* const kSuffixes[] = { "", "$pg", "$pl", "$ps", "$ty" };
    for (const char* suf : kSuffixes) {
        // peek = 本地优先 + 共享层 (类型库) 回退。共享化之前类型库符号就在本地表里,
        // 这里必须仍然看得见它们 —— replaceBuiltinCom 的判据 (内建 ComClass/ComInterface
        // 占裸键) 依赖这一档。
        const Symbol* hit = symTab.moduleScope()->peek(lower + suf);
        if (hit && !hit->isExternal) {
            return hit;
        }
    }
    return nullptr;
}

}  // namespace


bool Driver::collectModuleReferenceNames(
        const Module& module, std::unordered_set<std::string>& out) const {
    out.clear();
    if (module.filename.empty()) return false;
    std::ifstream in = ifstreamUtf8(module.filename, std::ios::binary);
    if (!in) return false;
    std::string src((std::istreambuf_iterator<char>(in)),
                    std::istreambuf_iterator<char>());
    if (src.empty() && !in.eof()) return false;

    auto isIdChar = [](unsigned char c) {
        return (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z')
            || (c >= '0' && c <= '9') || c == '_' || c >= 0x80;
    };
    auto lowerAppend = [&](const char* p, size_t n) {
        if (!n) return;
        std::string t;
        t.reserve(n);
        for (size_t i = 0; i < n; ++i) {
            unsigned char c = static_cast<unsigned char>(p[i]);
            t.push_back((c >= 'A' && c <= 'Z') ? static_cast<char>(c - 'A' + 'a')
                                               : static_cast<char>(c));
        }
        out.insert(std::move(t));
    };

    size_t i = 0;
    const size_t n = src.size();
    while (i < n) {
        unsigned char c = static_cast<unsigned char>(src[i]);
        if (isIdChar(c)) {
            size_t b = i;
            while (i < n && isIdChar(static_cast<unsigned char>(src[i]))) ++i;
            lowerAppend(src.data() + b, i - b);
            continue;
        }
        // 方括号转义名可以含空格/符号 (`[a b]`): 整段小写后也登记一份。
        if (c == '[') {
            size_t e = i + 1;
            while (e < n && src[e] != ']' && src[e] != '\r' && src[e] != '\n') ++e;
            if (e < n && src[e] == ']') {
                size_t b = i + 1, t = e;
                while (b < t && (src[b] == ' ' || src[b] == '\t')) ++b;
                while (t > b && (src[t - 1] == ' ' || src[t - 1] == '\t')) --t;
                if (t > b) lowerAppend(src.data() + b, t - b);
            }
        }
        ++i;
    }
    return true;
}

namespace {
// 符号名是否在模块引用集合中 (大小写不敏感; 兼容 [Name] 转义形式;
// 泛型物化扁名 Base_G<n>_Arg... 还要回看基名 Base —— 调用点写的是基名/OF 实参).
bool nameReferenced(const std::unordered_set<std::string>& refs,
                    const std::string& lowerName) {
    auto matchOne = [&](const std::string& nm) -> bool {
        if (refs.count(nm)) return true;
        for (size_t i = 1; i + 3 < nm.size(); ++i) {
            if (nm[i] != '_' || nm[i + 1] != 'g') continue;
            size_t j = i + 2;
            if (j >= nm.size() ||
                nm[j] < '0' || nm[j] > '9') continue;
            while (j < nm.size() && nm[j] >= '0' && nm[j] <= '9') ++j;
            if (j < nm.size() && nm[j] == '_' && refs.count(nm.substr(0, i))) {
                return true;
            }
        }
        return false;
    };
    if (lowerName.size() >= 2 && lowerName.front() == '['
        && lowerName.back() == ']') {
        return matchOne(lowerName.substr(1, lowerName.size() - 2));
    }
    return matchOne(lowerName);
}
}  // namespace

bool Driver::runCrossModuleResolution() {
    if (modules_.size() != analyzers_.size()) return false;

    // Fix 013: 为每个模块计算模块名 — 使用 module.moduleName (VB_Name)
    // 而非文件名stem, 确保与 clsSym->name / mapTypeRef 生成的类型名一致
    std::vector<std::string> moduleBaseNames;
    for (const auto& module : modules_) {
        moduleBaseNames.push_back(module->moduleName);
    }

    // 收集每个模块导出的Public符号: [模块索引] -> vector<Symbol*>
    std::vector<std::vector<const Symbol*>> exportedSymbols(modules_.size());
    for (size_t i = 0; i < analyzers_.size(); i++) {
        exportedSymbols[i] = analyzers_[i]->symbolTable().getPublicSymbols();
    }

    // 构建 "存储键 -> (模块索引, Symbol*)" 的全局查找表
    // Fix 010r-12: 使用storageKey()而非lowerName做去重键
    // 原因: Property Get/Let/Set同名但有不同storageKey ($pg/$pl/$ps)
    // 用lowerName去重会导致只有第一个变体(通常Get)被保留, Let/Set丢失
    // 消费模块的P6.7查找 lookupModuleByKind(name, PropertyLet) 会失败
    std::unordered_map<std::string, std::pair<size_t, const Symbol*>> globalPublicSyms;
    // 窗体 Public 过程的模块限定键表 (`<form>_<proc>`): 裸键先到先得之外,
    // 每家窗体各存一份 —— 限定调用 `frmX.Proc` 按限定符精确解析名字+形参表。
    std::unordered_map<std::string, std::pair<size_t, const Symbol*>> formQualifiedSyms;
    // 账 #305 §56.35: 标准模块之间**同名过程**的模块限定副本表
    // (`<modLower>$x$<storageKey>`)。裸键 globalPublicSyms 先到先得只留一份，
    // 于是 PD 里 `GetModifiedUpdateRectF` 同时存在于 Tools_Pencil / Tools_Paint /
    // Tools_Clone 三家时，后两家在消费模块里既没有形参表（缺省实参不补 → C2198）
    // 也没有返回 UDT（`intptr_t` 兜底 → C2440）。这里给撞名的每家各存一份，
    // 限定调用 `Mod.Proc` 按限定键精确取用；裸键路径零变化。
    std::unordered_map<std::string, std::pair<size_t, const Symbol*>> qualifiedProcSyms;
    auto isProcKind = [](SymbolKind k) {
        return k == SymbolKind::Sub || k == SymbolKind::Function
            || k == SymbolKind::PropertyGet || k == SymbolKind::PropertyLet
            || k == SymbolKind::PropertySet;
    };
    for (size_t i = 0; i < exportedSymbols.size(); i++) {
        for (const Symbol* sym : exportedSymbols[i]) {
            std::string sKey = sym->storageKey();
            // 同一个storageKey只保留第一个 (VB6行为: 先声明的优先)
            auto itExisting = globalPublicSyms.find(sKey);
            if (itExisting == globalPublicSyms.end()) {
                globalPublicSyms[sKey] = {i, sym};
            } else {
                // Fix 095: 标准模块过程优先于类成员 — 撞名时保留 .bas 版.
                // VB6 语义: 类 Public 成员不可裸调 (VB_PredeclaredId=False 时),
                // 裸名引用 (GenerateWebSocketKey()) 只能解析到标准模块的 Public
                // 过程. 先到先得规则在 mWebSocketUtils.bas 与 cWebSocketUtils.cls
                // 同名双定义 (GenerateWebSocketKey/StringToUTF8/UTF8ToString/
                // ComputeAcceptKey/GetHeaderValue/GetCloseCodeDescription) 时
                // 可能保留类版符号 → 裸调生成 vb6_<Class>_<Proc>() 缺 me 首参
                // → C2198 (cWebSocketClient.c 81 等 13 处).
                // 类版成员仍经 memberParams/memberProcKinds 表走显式限定调用
                // (obj.Method), 此处不丢失其任何信息.
                const Symbol* existing = itExisting->second.second;
                bool existingIsSetter = (existing->kind == SymbolKind::PropertyLet
                                         || existing->kind == SymbolKind::PropertySet);
                if (existingIsSetter && sym->kind == SymbolKind::PropertyGet) {
                    globalPublicSyms[sKey] = {i, sym};
                }
                // 账 #468: UDT 的成员表归**声明它的那模块**所有 —— 先到先得在这里不成立。
                // 消费模块自己解析 `As <跨模块 Type>` 时会先立一枚**无成员**的占位符号
                // (Fix 047 那一路), 它也进 getPublicSymbols(); 模块遍历顺序又不固定
                // (§B97), 于是占位版可能当上这个 sKey 的代表。下面那条回填闸门
                // (`localSym 空 && srcSym 非空 → 抄 srcSym`) 就拿不到东西可抄: 每个消费者
                // 都只抄到一枚空表, udtMembers 恒 0 ⇒ 定长数组成员的下标没有秩可问,
                // `me->Location.Coord(1)` 原样发进 C (cl C2064; Ray.vbp 95 处)。
                // 只在 空→非空 这一个方向换人, 所以与遍历顺序无关。
                else if (sym->kind == SymbolKind::UserDefinedType
                         && existing->kind == SymbolKind::UserDefinedType
                         && existing->udtMembers.empty() && !sym->udtMembers.empty()) {
                    globalPublicSyms[sKey] = {i, sym};
                }
                // 第377格: 类模块的 `Public <名> As New <类>` 字段与标准模块的
                // `Public <名>` 全局变量撞名时, 裸名只能解析到**标准模块**那枚 ——
                // 类字段在别的模块里根本不是全局名 (只能 obj.名)。先到先得会让
                // 类字段版当上代表 (遍历序不固定), 消费模块于是发裸名却没人声明
                // 它, 定义方 .h 也被 include 瘦身裁掉 → C2065。实测 VBMAN:
                // Tools.bas 的 ToolsUtf8 被 cVBMAN.cls 同名字段顶掉, 200 条 C2065。
                else if (sym->kind == SymbolKind::Variable
                         && existing->kind == SymbolKind::Variable) {
                    size_t curIdx = itExisting->second.first;
                    bool curIsClass = modules_[curIdx]->isClassModule;
                    bool newIsClass = modules_[i]->isClassModule;
                    if (curIsClass && !newIsClass) {
                        globalPublicSyms[sKey] = {i, sym};
                    }
                }
                // Fix 095: 过程符号撞名 — 类版已在, 标准 .bas 版到来时切换
                else if ((sym->kind == SymbolKind::Sub || sym->kind == SymbolKind::Function)
                         && (existing->kind == SymbolKind::Sub || existing->kind == SymbolKind::Function)) {
                    size_t curIdx = itExisting->second.first;
                    bool curIsClass = modules_[curIdx]->isClassModule;
                    bool newIsClass = modules_[i]->isClassModule;
                    if (curIsClass && !newIsClass) {
                        globalPublicSyms[sKey] = {i, sym};
                    }
                }
                // 共享化: 类模块 `Foo` 里有同名成员 (`Public Sub Foo`) 时, 两个符号的
                // storageKey 都是裸名 "foo", 谁先被遍历到谁当代表 —— 而 getPublicSymbols()
                // 走的是模块符号表 unordered_map 的遍历序, 共享化把类型库符号撤出该表后
                // 桶布局变了, 顺序跟着翻 (实测 VeList: 基线的代表是 Class, 共享化后变成 Sub
                // ⇒ 消费模块 lookup("VbPop") 不再是 Class ⇒ 头文件里 `#include "VbPop.h"`
                // 从 crossmod 段掉进实现段, emit-manifest 形状门报警).
                // 定序: 类型名只能解析到 Class (VB6 里类型名与过程名分属不同命名空间,
                // 裸名作为类型时唯一来源就是 Class 符号), 所以 Class 优先, 与遍历序无关。
                else if (sym->kind == SymbolKind::Class && existing->kind != SymbolKind::Class) {
                    globalPublicSyms[sKey] = {i, sym};
                }
                // 账 #305 §56.35: 两个不同**标准模块**的同类过程撞名 —— 裸键只能留一份,
                // 另一家的形参表/返回类型在消费模块里根本不存在。给每家各登记一份
                // `<modLower>$x$<sKey>`, 下面单独注入; 裸键代表不变 (先到先得/上列规则)。
                //
                // 第383格 (VBMAN ActiveX DLL): 撞名的另一侧是**类成员**时，标准模块那一家
                // 同样需要一份限定副本。`Common.Version(HostApp)` 写在 cVBMAN.cls 的
                // `Version` 里 —— 裸键被类自己那枚占着（本模块不注入），形参表问不到
                // ⇒ 实参按值读 `(*HostApp)`、`_has_HostApp` 不发 ⇒ C2198「参数太少」
                // （cVBMAN.c:11/17 实测）。只给**标准模块**那条腿登记：类成员那条腿
                // 维持改前（`$x$` 键不存在 = 限定查找落空，行为逐字不变）。
                if (isProcKind(sym->kind) && isProcKind(existing->kind)
                    && itExisting->second.first != i) {
                    const size_t prevIdx383 = itExisting->second.first;
                    if (!modules_[prevIdx383]->isClassModule) {
                        qualifiedProcSyms[Symbol::toLower(moduleBaseNames[prevIdx383])
                                          + "$x$" + sKey] = itExisting->second;
                    }
                    if (!modules_[i]->isClassModule) {
                        qualifiedProcSyms[Symbol::toLower(moduleBaseNames[i]) + "$x$" + sKey]
                            = {i, sym};
                    }
                }
            }
            // 窗体 Public 过程的**模块限定键表** (`<form>_<procKey>`): 裸键
            // globalPublicSyms 先到先得, 8 家窗体同名 SetFlatStyle 只有首家进得了
            // 上面的注入循环 —— 限定调用 `frmPaneContacts.SetFlatStyle x` 在消费
            // 模块里既无名可用也无形参表可问 (Outlook2013 frmMain:293-298 实测:
            // 首家之外的调用发成 hwnd.Proc 文本/实参被截断)。此表逐窗体各存一份,
            // 注入到每个消费者作用域的 `<form>_<proc>` 键下; 裸键查找永不命中
            // (键含限定前缀), 裸调路径零变化。
            if (modules_[i]->isFormModule
                && (sym->kind == SymbolKind::Sub || sym->kind == SymbolKind::Function
                    || sym->kind == SymbolKind::PropertyGet
                    || sym->kind == SymbolKind::PropertyLet
                    || sym->kind == SymbolKind::PropertySet)) {
                formQualifiedSyms[Symbol::toLower(moduleBaseNames[i]) + "_" + sym->lowerName] = {i, sym};
            }
        }
    }

    // 对每个模块，检查其模块级作用域中的所有符号
    // 找到未定义引用（在visit(IdentifierExpr)中可能失败的标识符）
    // 策略：遍历模块级作用域中尚未定义（但被引用的地方找不到）的标识符
    // 实际上更简单的做法：扫描每个模块的AST，找到所有IdentifierExpr引用的名称，
    // 如果在本地符号表中找不到，就在全局Public表中查找并注入外部符号

    // 但为了避免修改AST遍历，采用更简洁的方式：
    // 对每个模块，遍历全局Public表，如果该符号在本模块没有本地定义，且名称匹配
    // 某些被引用但未在本模块定义的标识符，就注入外部符号
    //
    // 更精确的方案：只遍历在visit(IdentifierExpr)中可能需要跨模块的符号类型
    // (Sub/Function/Variable/Constant)

    for (size_t i = 0; i < analyzers_.size(); i++) {
        SymbolTable& symTab = analyzers_[i]->symbolTable();
        // 只注入本模块源码真正引用到的外部 Public 符号。旧实现把全工程 Public
        // 符号逐模块各造一份 (PhotoDemon: ~2500 符号 × 539 模块 ≈ 130 万个 Symbol
        // 副本, 吃数 GB 内存 + 十几秒)。未引用符号对语义/发码没有消费点; Class 仍
        // 全量注入, 保住 DLL/CoClass 收集等按类名枚举的路径。
        std::unordered_set<std::string> refNames;
        const bool filterRefs =
            collectModuleReferenceNames(*modules_[i], refNames);

        for (const auto& [sKey, entry] : globalPublicSyms) {
            auto [srcIdx, srcSym] = entry;
            // 跳过本模块导出的符号
            if (srcIdx == i) continue;
            if (filterRefs
                && srcSym->kind != SymbolKind::Class
                && srcSym->kind != SymbolKind::UserDefinedType
                && srcSym->kind != SymbolKind::EnumType
                && !nameReferenced(refNames, srcSym->lowerName)) {
                continue;
            }

            // === ai/023 S03: 包导出边界 ===
            // 注入是跨模块符号可见的唯一通道, 在此过滤与 Private 的
            // "不导出即不可见" 完全同构。规则:
            //   - 源是包内模块且消费者不在同包 (宿主/另一包):
            //     只放行【导出模块】的 Public 成员 (清单 Friend=True 时含 Friend);
            //     非导出模块整模块不可见。
            //   - 源是宿主模块: 恒放行 (包消费宿主不受限)。
            //   - 同包模块之间: 恒放行 (Friend = 包内可见)。
            if (!modules_[srcIdx]->packageName.empty() &&
                modules_[srcIdx]->packageName != modules_[i]->packageName) {
                const std::string& srcPkg = modules_[srcIdx]->packageName;
                bool allowed = false;
                auto pit = packageExportInfos_.find(srcPkg);
                if (pit != packageExportInfos_.end() &&
                    pit->second.exportedModules.count(Symbol::toLower(moduleBaseNames[srcIdx]))) {
                    allowed = (srcSym->access == AccessLevel::Public) ||
                              (pit->second.friendVisible &&
                               srcSym->access == AccessLevel::Friend);
                }
                if (!allowed) {
                    continue;
                }
            }

            // 检查本模块是否已有此符号的本地定义
            // Fix 010r-12: Property变体需按kind分别检查 (Get/Let/Set各自独立)
            Symbol* localSym = nullptr;
            if (srcSym->kind == SymbolKind::PropertyGet ||
                srcSym->kind == SymbolKind::PropertyLet ||
                srcSym->kind == SymbolKind::PropertySet) {
                localSym = symTab.lookupModuleByKind(srcSym->name, srcSym->kind);
            } else if (srcSym->kind == SymbolKind::Class) {
                // Fix <vbeclipse> rev17: 类符号的"本地已定义"判据只认**本模块自有的**
                // 同名符号 (见 lookupOwnModuleSymbol 注释)。沿用 lookupModule 的名字级
                // 查找会把**刚注入进来的外部成员副本**也当成"本地定义": View.cls 的
                // `Property Get View` 一旦铺到某模块, 该模块的 `Class View` 就被判
                // "已有定义"而 SKIP; 而铺又是全工程性的, 结果这个类在任何模块里都不存在。
                // 同时保留内建 ComClass/ComInterface 占裸键这一档 —— ScrRun 的 coclass
                // Folder 要被工程类 Folder 顶掉 (下面 replaceBuiltinComSym 分支)。
                localSym = const_cast<Symbol*>(lookupOwnModuleSymbol(symTab, srcSym->name));
            } else {
                localSym = symTab.lookupModule(srcSym->name);
            }
            // 重载变体 (O3): 裸键被同源外部 head 占用时**不**拦变体 —
            // 消费模块需要重建 head+variants 组结构. 拦两种情况:
            // 本地(非外部)定义占裸键 → 整组让位; 外部 head 来自别的源模块
            // (先到先得已定主) 或同签名 → 不注入.
            bool ovlVariantAllowed = false;
            if (srcSym->isOverloadVariant && localSym && localSym->isExternal
                && localSym->sourceModule == moduleBaseNames[srcIdx]
                && !localSym->overloadFp.empty()
                && localSym->overloadFp != srcSym->overloadFp) {
                ovlVariantAllowed = true;
            }
            // Fix <vbeclipse>: 工程类与**类型库内建** coclass/接口同名时, 工程内定义优先.
            // 不 continue, 落到下方注入路径, 由 defineExternal(replaceBuiltinCom=true) 用
            // 工程 Class 符号替换内建符号。理由: 消费模块里这个名字原本被类型库符号占着
            // (如 ScrRun 的 coclass Folder / IFolder), 它的成员表是外部库的 —— 工程类
            // Folder.cls 的 AddView / ActiveViewId 等成员解析不到, 退回"数据字段"访问
            // (ucPerspective.c: `l_Folder->AddView` C2039 / `vb6_Folder_prop_let_
            // ActiveViewId((*Folder))` C2198). 替换后成员表/ memberProcKinds 齐备,
            // 且 mapTypeRef 走 Class 分支得到原生 vb6_cls_Folder*。
            // 注意: 仅替换内建 (isBuiltin) 占用者; 本地真实定义仍按老语义让位。
            bool replaceBuiltinComSym = false;
            if (localSym && srcSym->kind == SymbolKind::Class && !srcSym->isInterface
                && localSym->isBuiltin
                && (localSym->kind == SymbolKind::ComClass
                    || localSym->kind == SymbolKind::ComInterface)) {
                replaceBuiltinComSym = true;
            }
            if (localSym && !ovlVariantAllowed && !replaceBuiltinComSym) {
                // 第383格 (VBMAN ActiveX DLL): 裸键被**本模块的类成员**占着时，标准模块那
                // 一份仍要按限定键 `<modLower>$x$<key>` 落一份。
                // `Common.Version(HostApp)` 写在 cVBMAN.cls 的 `Version` 里 —— 全工程表里
                // 只有标准模块那枚被导出（类成员不进 getPublicSymbols），而注入这一站看到
                // 本地同名（类成员）就 `continue`，于是消费模块里**既无形参表也无限定键**：
                // 实参按值读成 `(*HostApp)`、`_has_HostApp` 不发 ⇒ C2198「参数太少」
                // （cVBMAN.c:11/17 实测）。只给**非类模块**的源登记：类成员那侧不新增键，
                // 裸键行为逐字不变（`$x$` 键永不被裸查找命中）。
                if (isProcKind(srcSym->kind) && isProcKind(localSym->kind)
                    && !modules_[srcIdx]->isClassModule
                    && Symbol::toLower(moduleBaseNames[srcIdx])
                       != Symbol::toLower(moduleBaseNames[i])) {
                    auto qExt383 = std::make_unique<Symbol>(
                        srcSym->kind, srcSym->name, srcSym->type,
                        srcSym->location, srcSym->access);
                    qExt383->isExternal = true;
                    qExt383->sourceModule = moduleBaseNames[srcIdx];
                    qExt383->W().params = srcSym->P().params;
                    qExt383->variableTypeName = srcSym->variableTypeName;
                    qExt383->access = srcSym->access;
                    symTab.defineExternal(std::move(qExt383), false,
                        Symbol::toLower(moduleBaseNames[srcIdx]) + "$x$" + sKey);
                }
                // Fix 177b: 引用类型库的同名 coclass 被本工程同名类模块遮蔽时,
                // **不替换符号**, 只在 builtin ComClass 上记下工程实现类名.
                // VB6 语义: 工程内定义优先于引用库 (VBMAN.vbp 定义 Class=Dictionary,
                // 同时引用 Microsoft Scripting Runtime 的 Scripting.Dictionary).
                // 为什么不整体替换 (Fix 177 首版): 代码生成期整条 coclass 晚绑定通路
                // (VARIANT 表示 / comDefaultMemberName / ComCall 参数打包 / 返回值
                // 解包) 都建立在类型库符号上, 换成工程类走早绑定通路会大面积改写
                // 生成代码, 87 处 cl 编译错误 (C2063/C2440/C2065...).
                // 现方案: `As Dictionary` 保持 coclass 类型 (晚绑定), 仅创建点
                // (New / Dim As New) 由 CCodeGen::comNewExprFor 改走工程类工厂
                // vb6_ComPack_<类>(vb6_cls_<类>_New()) → 真 IDispatch 包装 (ExeComBridge
                // 03 同通路), 运行期对象即工程类实例, 自有扩展成员 (Count/Exists)
                // 经包装器 GetIDsOfNames 正常分发, DISP_E_MEMBERNOTFOUND 不再出现.
                if (srcSym->kind == SymbolKind::Class
                    && localSym->isBuiltin
                    && (localSym->kind == SymbolKind::ComClass
                        || localSym->kind == SymbolKind::ComInterface)) {
                    localSym->comProjectImplClass = srcSym->name;
                }
                // 泛型 (G2) 暴露的存量洞回填: Fix 047 预注册只建"名字级" UDT
                // 占位符号 (无成员表), 消费模块字段类型推断落空 → String 字段
                // 按 Variant 发 (double)BSTR (普通跨模块 UDT 也复现, C2440).
                // 源模块此时已分析完, 把完整成员表回填进占位符号.
                if (srcSym->kind == SymbolKind::UserDefinedType &&
                    localSym->kind == SymbolKind::UserDefinedType &&
                    localSym->udtMembers.empty() && !srcSym->udtMembers.empty()) {
                    localSym->udtMembers = srcSym->udtMembers;
                }
                continue;  // 已有本地定义，不需要外部符号
            }

            // 注入外部符号
            auto extSym = std::make_unique<Symbol>(
                srcSym->kind, srcSym->name, srcSym->type,
                srcSym->location, srcSym->access
            );
            extSym->isExternal = true;
            extSym->sourceModule = moduleBaseNames[srcIdx];
            // 形参表 (params) 已并入 SymbolPayload, 由下面的 sharePayloadFrom 一并共享,
            // 不再单独逐字段深拷贝。
            extSym->isArray = srcSym->isArray;
            // 泛型 (G2) 暴露的存量洞: 跨模块 UDT 未复制成员表 → 消费模块成员
            // 类型全退化 Variant (普通 UDT 复现: g.V As String 被 Debug.Print
            // 按 Variant 发 (double)BSTR 强转 → C2440).
            if (srcSym->kind == SymbolKind::UserDefinedType) {
                extSym->udtMembers = srcSym->udtMembers;
            }
            // O3: 携带重载组身份 — storageKey() 据此把变体注入 "<name>$ov$<fp>"
            // 独立键, 裸键留给 head; 消费模块的 resolveOverload 走 lookupModuleOverloads
            // 收集整组后按实参打分选变体.
            extSym->overloadFp = srcSym->overloadFp;
            extSym->isOverloadVariant = srcSym->isOverloadVariant;
            extSym->ovlCount = srcSym->ovlCount;
            // 类符号: 成员面 (memberNames/memberReturnTypes/memberProcKinds/…) 不再逐字段
            // 深拷贝 —— 共享源符号的不可变载荷 (SymbolPayload), 注入只花一个 shared_ptr。
            // 注入之后的写点一律走 Symbol::W() 的 COW, 因此"注入那一刻的快照"语义
            // 与旧实现逐字节一致 (含 Fix 099 的 memberFieldDispids 快照)。
            extSym->sharePayloadFrom(*srcSym);
            if (srcSym->kind == SymbolKind::Class) {
                extSym->instancing = srcSym->instancing;
                extSym->isInterface = srcSym->isInterface;  // P6.4
                extSym->implementsNames = srcSym->implementsNames;  // P6.4
                extSym->interfaceMethodNames = srcSym->interfaceMethodNames;  // P6.4
                extSym->eventNames = srcSym->eventNames;  // P6.5
                // 账 #305 256: 与 eventNames 同索引的「哪几位形参按地址」也必须跟着复制 ——
                // P6.5 包装站按 eventNames 的下标读它，两份名单不同源就等于丢了答案。
                extSym->eventParamByAddr = srcSym->eventParamByAddr;
                extSym->comClsidStr = srcSym->comClsidStr;  // P6.8: CLSID
            }
            // Fix 010r-11 / Fix 015: 复制变量/返回类型名
            // - Variable: 用于跨模块类实例变量识别 (knownClassVars_)
            // - Function / PropertyGet: 用于 method chaining 的返回类型推断
            //   (getClassMethodReturnType 读取该字段判断链式调用能继续到哪一层)
            // 对其它 kind 该字段为空, 无副作用. 原先把此赋值放在 Variable-only 分支内,
            // 导致 Function/PropertyGet 外部符号丢失返回类型名, 链式调用解析失败.
            extSym->variableTypeName = srcSym->variableTypeName;
            // Fix 183: 复制 As New 标志 — 外部模块级 As New 变量在消费模块中
            // 同样需要惰性实例化守卫 (否则全局对象恒为 NULL).
            extSym->isNewVar = srcSym->isNewVar;
            // Fix 017: 复制常量值 (EnumMember / Constant 跨模块注入后需保留值).
            // 外部 EnumMember 若 hasConstValue=false, cgen 会发出裸标识符 (如
            // HASH_ALG_SHA256) 而非数值 → C2065. 此前外部符号构造只复制
            // kind/name/type/location/access, 丢失 hasConstValue/constIntValue.
            // Fix 081d: 也复制 constStringValue/constFloatValue, 否则字符串常量跨模块时丢失.
            extSym->hasConstValue = srcSym->hasConstValue;
            extSym->constIntValue = srcSym->constIntValue;
            extSym->constType = srcSym->constType;
            extSym->constStringValue = srcSym->constStringValue;
            extSym->constFloatValue = srcSym->constFloatValue;
            extSym->constBoolValue = srcSym->constBoolValue;
            if (srcSym->kind == SymbolKind::Variable) {
                extSym->dimCount = srcSym->dimCount;
            }

            symTab.defineExternal(std::move(extSym), replaceBuiltinComSym);
        }
    }

    // 窗体 Public 过程的模块限定二级键注入 (`<form>_<proc>`): 每家窗体各一份,
    // 限定调用 `frmX.Proc` 在 cgen 按 `<form>_<proc>` 精确取名字+形参表
    // (cgen_expr_member_form_builtin 的跨窗体函数扫描 / cgen_expr_call_callee_params)。
    // 键含限定前缀, 裸键查找永不命中 —— 裸调路径零变化。
    for (size_t i = 0; i < analyzers_.size(); i++) {
        SymbolTable& symTab = analyzers_[i]->symbolTable();
        if (!symTab.moduleScope()) continue;
        std::unordered_set<std::string> refNames;
        const bool filterRefs =
            collectModuleReferenceNames(*modules_[i], refNames);
        for (const auto& [qKey, qEntry] : formQualifiedSyms) {
            auto [qSrcIdx, qSym] = qEntry;
            if (qSrcIdx == i) continue;   // 本模块自己的过程, 裸键已可见
            if (filterRefs &&
                !(nameReferenced(refNames, Symbol::toLower(moduleBaseNames[qSrcIdx]))
                  && nameReferenced(refNames, qSym->lowerName))) {
                continue;
            }
            auto qExt = std::make_unique<Symbol>(
                qSym->kind, qSym->name, qSym->type, qSym->location, qSym->access);
            qExt->isExternal = true;
            qExt->sourceModule = moduleBaseNames[qSrcIdx];
            qExt->W().params = qSym->P().params;
            qExt->variableTypeName = qSym->variableTypeName;
            qExt->access = qSym->access;
            symTab.moduleScope()->define(std::move(qExt), qKey);
        }
    }

    // 账 #305 §56.35: 跨模块同名过程的模块限定副本 (`<modLower>$x$<procKey>`)。
    // 与上面窗体那一段同构, 只有撞名的标准模块过程才在这里(表本身是稀疏的);
    // 裸键 `lookup*`/`lookupModule*` 永不命中这种含 `$x$` 的键 ⇒ 非限定路径零变化。
    for (size_t i = 0; i < analyzers_.size(); i++) {
        SymbolTable& symTab = analyzers_[i]->symbolTable();
        if (!symTab.moduleScope()) continue;
        std::unordered_set<std::string> refNames;
        const bool filterRefs =
            collectModuleReferenceNames(*modules_[i], refNames);
        for (const auto& [qKey, qEntry] : qualifiedProcSyms) {
            auto [qSrcIdx, qSym] = qEntry;
            if (qSrcIdx == i) continue;   // 本模块自己的过程, 裸键已可见
            if (!qSym || qSym->isOverloadVariant) continue;
            if (filterRefs &&
                !(nameReferenced(refNames, Symbol::toLower(moduleBaseNames[qSrcIdx]))
                  && nameReferenced(refNames, qSym->lowerName))) {
                continue;
            }
            auto qExt = std::make_unique<Symbol>(
                qSym->kind, qSym->name, qSym->type, qSym->location, qSym->access);
            qExt->isExternal = true;
            qExt->sourceModule = moduleBaseNames[qSrcIdx];
            qExt->W().params = qSym->P().params;
            qExt->variableTypeName = qSym->variableTypeName;
            qExt->access = qSym->access;
            symTab.defineExternal(std::move(qExt), false, qKey);
        }
    }

    // tB Inherits (ai/022 B09b, 实测见 022 D39): 祖先模块里 **Private** 的 UDT/Enum 类型符号,
    // 凡被继承字段用到的, 也注进消费者作用域。
    // 为什么必须注: 继承字段是**按值**嵌进派生结构体的, 类型名在消费者模块解不出来时 mapTypeRef
    // 回落到 `void*` —— x64 上 sizeof(void*) 恰好等于小 UDT 的尺寸, 布局"巧合正确"、断言全绿;
    // x86 上短 4 字节 → 该字段之后每个继承字段的偏移全错, 而 _New() 又按短了的 sizeof 分配
    // → 基类那份过程写后面的字段就是越界写 (Inh.vbp 在 x86 段错误就是这个形状)。
    // 只沿 Inherits 链补、只补"被继承字段用到"的名字、本地已有同名符号一律不抢 → 不写 Inherits
    // 的工程一个符号都不会多。类型**定义**的文本早就在基类自己的 .h 里 (visit(TypeDecl) 不分访问
    // 级别, 还带 VB6_TYPE_<X>_DEFINED 守卫), 这里缺的从来只是名字。
    if (!classes_.empty()) {
        std::unordered_map<const Module*, size_t> modIndexOf;
        for (size_t k = 0; k < modules_.size(); k++) modIndexOf[modules_[k].get()] = k;
        for (size_t i = 0; i < analyzers_.size(); i++) {
            auto itSelf = classes_.find(ifaceLower(modules_[i]->moduleName));
            if (itSelf == classes_.end() || itSelf->second.mod != modules_[i].get()) continue;
            const ClassChainView& self = itSelf->second;
            if (self.chainBroken || self.baseKey.empty() || self.inhFields.empty()) continue;
            std::unordered_set<std::string> needNames;   // 只看 SimpleTypeRef (与本洞无关的形状不外扩)
            for (Decl* d : self.inhFields) {
                if (!d || d->kind != ASTNodeKind::VariableDecl) continue;
                VariableDecl& v = static_cast<VariableDecl&>(*d);
                if (!v.asType || v.asType->kind != ASTNodeKind::SimpleTypeRef) continue;
                needNames.insert(ifaceLower(static_cast<SimpleTypeRef&>(*v.asType).name));
            }
            if (needNames.empty()) continue;
            SymbolTable& symTab = analyzers_[i]->symbolTable();
            const std::string selfKey = ifaceLower(modules_[i]->moduleName);
            for (const std::string& ancKey : self.chain) {
                if (ancKey == selfKey) continue;
                auto itAnc = classes_.find(ancKey);
                if (itAnc == classes_.end() || !itAnc->second.mod) continue;
                auto itIdx = modIndexOf.find(itAnc->second.mod);
                if (itIdx == modIndexOf.end() || !analyzers_[itIdx->second]) continue;
                SymbolTable& ancTab = analyzers_[itIdx->second]->symbolTable();
                if (!ancTab.moduleScope()) continue;
                for (const auto& kv : ancTab.moduleScope()->symbols()) {
                    const Symbol* ts = kv.second.get();
                    if (!ts) continue;
                    if (ts->kind != SymbolKind::UserDefinedType && ts->kind != SymbolKind::EnumType)
                        continue;
                    if (!needNames.count(ifaceLower(ts->name))) continue;
                    if (symTab.lookupModule(ts->name)) continue;   // 本地已有/已注入 → 不抢
                    auto extSym = std::make_unique<Symbol>(
                        ts->kind, ts->name, ts->type, ts->location, ts->access);
                    extSym->isExternal = true;
                    extSym->sourceModule = itAnc->second.mod->moduleName;
                    if (ts->kind == SymbolKind::UserDefinedType) extSym->udtMembers = ts->udtMembers;
                    symTab.defineExternal(std::move(extSym));
                }
            }
        }
    }

    // O3: 外部重载组已注入各模块表 — 补跑各模块分析期"当时查无此名"的调用点,
    // 让语义层把变体后缀写回 AST (cgen 只消费 calleeOvlSuffix, 不做选择).
    for (auto& analyzer : analyzers_) {
        analyzer->resolveDeferredCrossModuleOverloads();
    }

    if (diag_->hasErrors()) return false;
    return true;
}

} // namespace vb6c3
