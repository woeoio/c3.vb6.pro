#pragma once
// VB6语义分析器 - 符号表构建 + 类型检查
// 两遍扫描: Pass1收集声明, Pass2分析过程体

#include "ast/ast.hpp"
#include "ast/ast_visitor.hpp"
#include "semantics/symbol_table.hpp"
#include "semantics/type_system.hpp"
#include "semantics/generics_registry.hpp"
#include "semantics/interfaces_registry.hpp"
#include "semantics/class_chain_registry.hpp"  // tB 类继承 (B07b)
#include "common/diagnostics.hpp"
#include <string>
#include <map>
#include <set>
#include <memory>
#include <unordered_set>
#include <utility>
#include <vector>
#include <iostream>

namespace vb6c3 {

// 全工程共享的只读名字集合: 内部只持一枚 shared_ptr (539 个模块不各自深拷),
// count() 保留 .count(...) 调用形态供静态哨兵核对唯一消费点。
struct SharedNameSet {
    std::shared_ptr<const std::unordered_set<std::string>> data;

    SharedNameSet() = default;
    SharedNameSet(std::shared_ptr<const std::unordered_set<std::string>> s)
        : data(std::move(s)) {}
    SharedNameSet& operator=(std::shared_ptr<const std::unordered_set<std::string>> s) {
        data = std::move(s);
        return *this;
    }
    size_t count(const std::string& key) const {
        return data ? data->count(key) : 0;
    }
};

// 成员级 `Implements I.M[, I.N]` 尾子句的定位键 (tB 扩展, ai/022 B02b):
// (所属过程声明节点, 子句在该声明尾部列表中的序号).
using IfaceClauseRef = std::pair<const Decl*, size_t>;

// 把 VB6 内置对象/函数/常量注册进给定符号表 (供 Driver 全工程只造一份共享表)
void registerVb6Builtins(SymbolTable& tab);

// ============================================================
// 语义分析器
// ============================================================

class SemanticAnalyzer : public ASTVisitor {
public:
    SemanticAnalyzer(Diagnostics& diag, bool verbose = false);

    // 分析整个模块 (两遍扫描)
    bool analyze(Module& module);

    // 打印符号表
    void dumpSymbols(std::ostream& os) const;

    // 获取符号表 (供后续阶段使用)
    SymbolTable& symbolTable() { return symTab_; }
    const SymbolTable& symbolTable() const { return symTab_; }
    // Driver 已通过 sharedScope 挂好全工程共享的内建表时, analyze() 不再本地重注册一份
    void setSkipBuiltinRegistration(bool skip) { skipBuiltinRegistration_ = skip; }

    // 获取类型系统
    TypeSystem& typeSystem() { return typeSys_; }

    // --- ASTVisitor overrides ---
    // 声明
    void visit(SubDecl& node) override;
    void visit(FunctionDecl& node) override;
    void visit(PropertyDecl& node) override;
    void visit(TypeDecl& node) override;
    void visit(TypeMember& node) override;
    void visit(EnumDecl& node) override;
    void visit(EnumMember& node) override;
    void visit(DeclareDecl& node) override;
    void visit(EventDecl& node) override;
    void visit(DelegateDecl& node) override;
    void visit(ConstDecl& node) override;
    void visit(VariableDecl& node) override;
    void visit(ParameterDecl& node) override;

    // 语句
    void visit(Block& node) override;
    void visit(AssignmentStmt& node) override;
    void visit(SetStmt& node) override;
    void visit(LetStmt& node) override;
    void visit(IfStmt& node) override;
    void visit(ElseIfClause& node) override;
    void visit(ForStmt& node) override;
    void visit(ForEachStmt& node) override;
    void visit(DoLoopStmt& node) override;
    void visit(WhileWendStmt& node) override;
    void visit(SelectCaseStmt& node) override;
    void visit(CaseClause& node) override;
    void visit(WithStmt& node) override;
    void visit(GoToStmt& node) override;
    void visit(GoSubStmt& node) override;
    void visit(OnGoSubStmt& node) override;  // P17.4
    void visit(OnGoToStmt& node) override;  // P18-A
    void visit(MidStmt& node) override;  // P18-A
    void visit(ReturnStmt& node) override;
    void visit(OnErrorStmt& node) override;
    void visit(ResumeStmt& node) override;
    void visit(ErrorStmt& node) override;
    void visit(ExitStmt& node) override;
    void visit(CallStmt& node) override;
    void visit(ReDimStmt& node) override;
    void visit(LabelStmt& node) override;
    void visit(OptionStmt& node) override;
    void visit(LocalDeclStmt& node) override;
    // 文件I/O
    void visit(OpenStmt& node) override;
    void visit(GetStmt& node) override;
    void visit(PutStmt& node) override;

    // 表达式
    void visit(BinaryExpr& node) override;
    void visit(UnaryExpr& node) override;
    void visit(LiteralExpr& node) override;
    void visit(IdentifierExpr& node) override;
    void visit(MemberAccessExpr& node) override;
    void visit(DictionaryAccessExpr& node) override;
    void visit(IndexOrCallExpr& node) override;
    void visit(NewExpr& node) override;
    void visit(TypeOfExpr& node) override;
    void visit(AddressOfExpr& node) override;
    void visit(MeExpr& node) override;
    void visit(WithMemberExpr& node) override;

    // 类型引用
    void visit(SimpleTypeRef& node) override;
    void visit(ArrayTypeRef& node) override;
    void visit(FixedStringTypeRef& node) override;

    // 模块 (两遍入口)
    void visit(Module& node) override;

    // 跨模块重载延后解析 (O3): 本模块分析时其它模块的 Public 组尚未注入
    // (runCrossModuleResolution 在其后), 故 visit(IndexOrCallExpr) 对当时查无
    // 此名的调用点记下 节点+实参类型; Driver 注入完成后调本方法逐点补跑
    // resolveOverload, 把 calleeOvlSuffix 写回 AST. 名称最终不属于任何重载组
    // 的点原样放过 (维持旧行为).
    void resolveDeferredCrossModuleOverloads();

    // 类继承 (tB, B07b): 这个名字是不是某个祖先类自己声明的成员 (字段或过程)?
    // 合并只发生在 Class 符号的成员表上, 模块作用域里没有它的过程符号 → 裸名会静默生成
    // 空调用, 所以发码前必须报错 (见 visit(IdentifierExpr) 的调用点)。
    bool declaredByAncestor(const std::string& name) const;
    // 账 #232①: 裸写的画布动词 (Cls / PSet / Circle) 折成 Me.<动词> —— 判据与后果写在定义处
    void foldBareCanvasVerb(ExprPtr& callee);
    // 账 #305 (§B227): 不写括号的画布动词语句 (`Me.Scale` / 裸 `Scale`) 折成零实参调用,
    // 让两条写法落到**同一条码头**。判据与后果写在定义处。
    void foldParenlessCanvasVerbCall(ExprPtr& callee);
    // 虚方法 (tB, B08b): 本类体内对这个名字的调用必须走虚槽 (有后代 Overrides 了它)
    bool virtualCallNeedsDispatch(const std::string& name) const;

    // <vbeclipse>: 这个名字是不是**工程级**已有的名字 —— 是就不是"未声明的标识符"，
    // 也就不该走 VB6 的隐式 Variant 声明。两种事实、两种位置，缺一不可：
    //   1) 标准模块的 Public 过程名，**裸名**位即算。跨模块注入 (runCrossModuleResolution)
    //      跑在逐模块分析之后，所以分析当刻符号表里还没有它；而那条注入又是"先到先得"，
    //      于是这里抢先登记的隐式 Variable 会把真正的 `Module1.ShowForm2` 挤掉，调用发成
    //      一个被局部变量遮蔽的裸名 → C2063 (实测 ext_show_test Form1.c 104)。
    //   2) 模块名，只算 `Mod.成员` 的**限定符**位 (memberObjCtx_)。VB6 里模块名不是可
    //      挪用的变量名；登记成 Variant 变量后 `obj.成员` 先命中"Variant 持有 COM 对象"
    //      那一档，整条模块限定路被跳过，调用静默退化成晚绑定并恒返 0
    //      (实测 test_modulemethod: 期望 30/21，实得 0/0)。
    // 数据由 driver 在逐模块分析前从**已解析的 AST** 算好下发 (下面两个 setter)。
    bool namesProjectLevel(const std::string& name) const;
    // 文档隐式对象 (账 #217 第二刀): `UserControl.hDC` / `PropertyPage.hWnd` /
    // `Extender.Tag` / `Ambient.UserMode` / `VBA.Len(x)` 站在**限定符位**上的那个名字。
    // VB6 只在对应类别的文档里给前四个 (见 Module::docKind)，`VBA` 是全局库前缀、任何模块都有。
    // 成员与类型由发码层按 kHostPseudoRows 那张表回答 (账 #159)，语义层在这里唯一要做的
    // 是别把它当未声明的名字 —— 开着 Option Explicit 时那是每条一次的 VB3001，
    // 关着时更实在: 会登记成一枚隐式 Variant 局部并在发码里真发出来 (实测 `VBA` 那枚)。
    bool isDocumentHostObject(const std::string& name, bool qualifierPos) const;
    // 裸写的文档成员（账 #219）：判据 = 宿主伪成员表的 HPF_BARE 列，定义处写清了。
    bool isDocumentBarePseudoMember(const std::string& name) const;
    // 账 #278 §B105: 「答案由一条专用码头给出」的那几行（表的 HPF_CHANNEL 列）—— **两个位都合法**，
    // 因为集合名当限定符用是 VB6 的常规写法（`Controls.Add(...)` / `For Each c In Controls`）。
    bool isDocumentChannelMember(const std::string& name) const;
    // 上条的两份数据源。driver 在逐模块分析开始前从**已解析的 AST** 算好，各分析器
    // 各持一份 (名字表很小，复制比lifetime 推理便宜)。分开几条而不是一条: 各位要的事实
    // 不同 (裸名位 / 限定符位)，合成一条就把"模块名"和"过程名"混成一锅。
    // 第三份 (Public Const / Public Enum 成员) 是**位置无关**的: 裸名位就是它的合法位置。
    void setProjectModuleNames(std::shared_ptr<const std::unordered_set<std::string>> s) {
        projModuleNames_ = std::move(s);
    }
    void setProjectPublicProcNames(std::shared_ptr<const std::unordered_set<std::string>> s) {
        projPublicProcs_ = std::move(s);
    }
    // 账 #278 (§B106): 标准模块的模块级 Public Const / Public Enum 成员 —— VB6 里与 Public
    // 过程同格 (工程级裸名可见)。这份名单只由 driver 从 AST 算一次; 语义层只问, 不自己扫声明。
    void setProjectPublicConstNames(std::shared_ptr<const std::unordered_set<std::string>> s) {
        projPublicConsts_ = std::move(s);
    }
    // 账 #278 (§B118): 标准模块的**模块级 Public 变量** —— 与 Public 过程/常量同格, 裸名位就是
    // 它的合法位置 (VB6 工程级全局)。缺这一档 = 跨模块引用必配一条假 VB3001 (PhotoDemon 里
    // 3693 条的主因), 且类型退化成 Variant。只收 .bas 的 Public: 类/窗体模块的 Public 变量是
    // **实例成员** (必须经对象名访问), 不是工程级裸名; Private 永远不跨模块; Friend 在标准模块
    // 里 VB6 本来就不认, 不收。名单同样只由 driver 从已解析的 AST 算一次。
    void setProjectPublicVarNames(std::shared_ptr<const std::unordered_set<std::string>> s) {
        projPublicVars_ = std::move(s);
    }
    // 账 #278 (§B110): 工程内**窗体模块名**。窗体名在裸名位就是 VB6 的默认实例
    // （`Unload TmForm2` / `Set f = TmForm2`），发码侧 `cgen_expr_ident_symbol.inc` 那条支路答
    // `vb6_form_hwnd_<名>()`，两边同源 = Driver::collectFormModuleNames()（唯一建造点）。
    // 与模块名那份的分别：模块名只在**限定符位**合法（`Mod.成员`），窗体名两个位都合法。
    void setProjectFormNames(std::shared_ptr<const std::unordered_set<std::string>> s) {
        projFormNames_ = std::move(s);
    }
    // 当前正在分析的标识符是否站在 `Mod.成员` 的限定符位上 (visit(MemberAccessExpr) 置位)。
    bool memberObjCtx_ = false;
    // 全工程共读一份 (shared_ptr 由 Driver 持有): 旧实现 539 模块各拷贝 5 张
    // 名字表 (PhotoDemon 每份数千项, 累计百万级字符串堆分配)。
    SharedNameSet projModuleNames_;
    SharedNameSet projPublicProcs_;
    SharedNameSet projPublicConsts_;
    SharedNameSet projPublicVars_;  // 账 #278 §B118: 标准模块 Public 变量
    SharedNameSet projFormNames_;   // 账 #278 §B110: 窗体模块名 (默认实例)

    // 类继承 (tB, B08c): `obj.<成员>` 的 Protected 越权判定, 命中即报错并返回 true。
    // 只在"接收者解析得出工程类 + 链上最近的声明者把它声明成 Protected + 当前模块不在那条
    // 家族链上"三者同时成立时报错; 任一不成立 (含解析不出接收者) 一律放过 —— 漏报可以补,
    // 把能编译的代码判成越权不可接受。红线同 D29-1: 绝不去 driver_crossmod 的逐字段成员表
    // 拷贝里按级别过滤, 那会把越权退化成运行期才炸的晚绑定 COM 调用。
    bool checkProtectedVisibility(const Expr& obj, const std::string& member,
                                  const SourceLocation& loc);
    // stage 2.8 登记表里"就是本模块"的那个类视图; 未登记 (泛型模板 / 接口宿主) 返回 nullptr。
    const ClassChainView* selfClassView() const;

    // 泛型 (tB, G3): 模板登记表只读视图 (driver 在逐模块分析前注入).
    void setGenericRegistry(const GenRegistry* reg) { genReg_ = reg; }
    // ai/023 S03: 包导出边界屏蔽表 (lowerName → 包名)。driver 在跨模块注入后、
    // resolveDeferredCrossModuleOverloads 之前下发; 延后调用点命中即报 VB7006,
    // 否则该名字只会是 stage-3 的 3001 警告 + cgen 期 C2xxx。
    void setBlockedPackageNames(std::map<std::string, std::string> m) {
        blockedPkgNames_ = std::move(m);
    }
    // ai/023 S03: 名字命中包屏蔽表 → 报 VB7006 并返回 true (调用点改走错误路径)。
    bool reportIfPackageBlocked(const std::string& name, SourceLocation loc);
    // ai/023 S04: 类名命中包屏蔽表 (非导出包类) → 报 VB7006 并返回 true。
    // 同一类名可能被多处引用 (Dim/New/参数), 内部去重只报一次。
    bool reportIfPackageClassBlocked(const std::string& name, SourceLocation loc);
    void setBlockedPackageClasses(std::map<std::string, std::string> m) {
        blockedPkgClasses_ = std::move(m);
    }
    // ai/084a M1: 类成员访问级别预计算表 (driver 建好, 只读下发; 见 symbol_table.hpp 注释)。
    // M2 消费: visit(MemberAccessExpr) 解析出接收者类后, Private 成员越界 → 3028。
    void setMemberAccessTable(const MemberAccessTable* t) { memberAccess_ = t; }
    // ai/084c: 类名(小写) → Class_Initialize 形参个数 (无该过程记 0, 非工程类不在表内)。
    // driver 从 AST 预计算下发 (visit 期查不到跨模块类符号, 同 memberAccess_ 的理由)。
    void setCtorParamCounts(std::map<std::string, int> m) { ctorParams_ = std::move(m); }
    // Interface 契约 (tB, B02): stage 2.7 建好的只读登记表, 供 Implements 分叉判定.
    void setInterfaceRegistry(const IfaceRegistry* reg) { ifaceReg_ = reg; }
    // 账 #305 第48刀: 已加载 typelib 的接口名集合 (小写全名 + 末段)。Implements 命中即视为
    // "已知外部接口" → 不再报 VB3044 (纯噪音消除)。刻意不进 ifaceReg_、不改 codegen: 严格逐槽
    // 校验会把 VB6-safe sink (As Long / 具名对象) 判成 SemInterfaceSignatureMismatch error;
    // legacy 收割走 clsSym->implementsNames, 与此无关。
    void setTypelibIfaceNames(const std::set<std::string>* names) { typelibIfaces_ = names; }
    // 委托式实现 (tB, B10): stage 2.7 Pass D 的裁决表; 命中的 (类, 接口) 对整份契约
    // 由被委托对象满足, 逐槽 VB3012 不再报.
    void setViaRegistry(const ViaRegistry* reg) { viaReg_ = reg; }
    // 类继承 (tB, B07b): stage 2.8 链登记表 (祖先声明的只读视图), 供裸名继承成员判定.
    void setClassChainRegistry(const ClassChainRegistry* reg) { clsreg_ = reg; }
    // 推断成功的实例化请求 (驱动 fixpoint 物化) — 取空语义.
    struct GenInstRequest {
        std::string flat;                  // 小写扁名
        std::string base;                  // 模板名 (原大小写)
        std::vector<std::string> args;     // 类型实参名 (扁名)
    };
    std::vector<GenInstRequest> takeGenericRequests() {
        std::vector<GenInstRequest> out;
        out.swap(genericRequests_);
        return out;
    }
    // 物化器注入的特化过程增量分析 (模块常规分析已结束时的补注册路径):
    // 对给定声明按 pass1 注册 + pass2 体分析 走一遍 (与 visit(Module) 同构).
    void analyzeExtraDecls(const std::vector<Decl*>& decls);
    // b877: 语义 Pass 2 之前预注册跨模块标准模块的 Public 模块级数组变量。
    // 否则 ReDim 裸名在消费模块里查不到全局数组，会被误当成过程级隐式局部数组，
    // 遮蔽定义模块的全局数组（CompositionNodes: project_read 的 ReDim node(...)）。
    void preRegisterExternalPublicArray(const VariableDecl& decl,
                                        const std::string& sourceModule);

    // Fix 197: 枚举成员常量求值的对外入口 — Driver 在 Pass 1 前预注册跨模块
    // Public Enum 成员时调用 (evalOptionalDefault 查符号表发生在 Pass 1 期间,
    // 而 runCrossModuleResolution 在其后, 跨模块枚举成员必须预注册).
    static bool evalEnumConstIntForDriver(ASTNode* expr, int64_t& result,
                                          const SymbolTable* st = nullptr,
                                          const std::map<std::string, int64_t>* localConsts = nullptr);

private:
    Diagnostics& diag_;
    SymbolTable symTab_;
    TypeSystem typeSys_;
    bool verbose_;

    // 分析状态
    int pass_ = 0;              // 当前遍次 (1=声明收集, 2=体分析)
    Module* currentModule_ = nullptr;
    Symbol* currentProc_ = nullptr;  // 当前过程符号

    // 表达式类型推导结果 (最近一次表达式访问的推导类型)
    Vb6Type lastExprType_ = Vb6Type::Unknown;

    // Option Explicit 标志
    bool optionExplicit_ = false;

    // P22: DefType mapping - letter -> implicit type
    Vb6Type defTypeMap_[26];  // index = toupper(letter) - 'A', default Variant
    bool defTypeActive_ = false;  // whether any DefType is declared

    // With 语句对象类型栈
    std::vector<Vb6Type> withStack_;

    // 已声明的标签 (用于GoTo检查)
    std::vector<std::string> declaredLabels_;

    // --- Interface 契约 (tB, B02) ---
    // 新式接口的严格契约比对 (error 级): 槽表来自 stage 2.7 登记表, 实现侧按
    // 同一套 ifaceSlotKey/ifaceSigFromDecl 规范函数取名 (源码签名口径).
    // 与 legacy VB6 Implements (warn 级 + IFace_M 命名约定) 互斥, 见 analyze() 分叉.
    void checkNewStyleInterface(const Module& module, const IfaceView& view,
                                const std::string& writtenName, const SourceLocation& loc,
                                std::set<IfaceClauseRef>& boundClauses);
    // 成员级 `Implements I.M[, I.N]` 子句 (tB, B02b) 的兜底诊断: 每条子句都必须被某个
    // 新式契约比对接纳, 否则它就是静默失效的摆设; 非类模块里的子句一并在此报错.
    void checkMemberImplementsClauses(const Module& module,
                                      const std::set<IfaceClauseRef>& boundClauses);
        std::vector<std::pair<std::string, SourceLocation>> gosubTargetLabels_;  // P12.5: GoSub引用的标签+位置

    // ---- 内部辅助 ----

    // 解析TypeRefPtr为Vb6Type
    Vb6Type resolveTypeRef(ASTNode* typeRef);
    Vb6Type resolveTypeOrDefault(const std::string& name, ASTNode* typeRef);  // P22: DefType-aware

    // 注册单个声明到符号表 (Pass1)
    void registerDecl(Decl& decl);

    // 注册VariableDecl
    void registerVariable(VariableDecl& decl);

    // 注册ConstDecl
    void registerConstant(ConstDecl& decl);
    // b852: 在模块级 Const 注册之后折 UDT 定长数组成员各维上下界。
    void fillTypeMemberFixedBounds(TypeDecl& node);

    // 分析语句列表
    void analyzeStmtList(StmtList& stmts);

    // 分析表达式并返回推导类型
    Vb6Type analyzeExpr(Expr& expr);

    // 检查赋值类型兼容性
    void checkAssignment(Vb6Type targetType, Vb6Type valueType,
                         const SourceLocation& loc, const std::string& context);

    // 检查过程调用参数
    void checkCallArgs(Symbol* procSym, IndexOrCallExpr& callNode);

    // --- Delegate 辅助 (semantic_analyzer_expr.cpp) ---
    // typeName 解析为 SymbolKind::Delegate 时返回其符号, 否则 nullptr.
    Symbol* lookupDelegateSym(const std::string& typeName);
    // 校验 proc 是否匹配 del 签名 (procKind/返回类型/逐参类型与ByVal/参数个数).
    bool checkDelegateSignature(Symbol* del, Symbol* proc, SourceLocation loc);
    // checkDelegateSignature 的无诊断版 (重载候选集筛选用)
    bool matchesDelegateSignature(Symbol* del, Symbol* proc);
    // 重载签名指纹 (tB 式, O1): 有资格分组 (非类模块的 Sub|Function、不含 ParamArray)
    // 时返回 "F|S : 每个参数 <type码><b|r>[o] : R<retType码>"，否则空串。
    std::string computeOverloadFp(const Symbol& sym) const;
    // 重载选择 (O2): 逐参打分 4=精确 / 2=隐式可转 / 1=Variant形参兜底 / 0=淘汰,
    // 求和取最高分唯一者; 平手报歧义、全淘汰报无匹配, 两者都回落 head 继续编译。
    // suffixOut = 选定变体键后缀 ("" = head/非重载), 供 cgen 定形 C 名。
    int ovlScoreParam(Vb6Type argT, const ParameterInfo& p);
    Symbol* resolveOverload(Symbol* head, const std::vector<Vb6Type>& argT,
                            SourceLocation loc, std::string& suffixOut);

    // 跨模块重载延后解析的登记项 (见 public resolveDeferredCrossModuleOverloads)
    struct DeferredXmodCallSite {
        IndexOrCallExpr* node;
        std::string identName;
        std::vector<Vb6Type> argTypes;
        // 泛型 (tB, G3): 逐位置实参"是否数组"标记 — 记录时局部作用域尚在,
        // 可靠查得数组符号 (argTypes 里数组变量只带**元素类型**不带 Array 位,
        // 且延后绑定期局部作用域已弹出无法回查). 专供 T() 形参位推断, 不污染
        // argTypes (后者兼作已发货的跨模块重载打分输入).
        std::vector<bool> argIsArray;
        SourceLocation loc;
    };
    std::vector<DeferredXmodCallSite> deferredXmodCalls_;
    // ai/023 S03: 本模块被包导出边界屏蔽的名字 (lowerName → 包名), 见 setBlockedPackageNames
    std::map<std::string, std::string> blockedPkgNames_;
    // ai/023 S04: 非导出包类 (lowerClassName → 类名); 与 reportedBlockedClasses_
    // 配合, 同一类名多处引用只报一次 VB7006。
    std::map<std::string, std::string> blockedPkgClasses_;
    std::set<std::string> reportedBlockedClasses_;
    // ai/084a M1/M2: 成员访问级别表 + 接收者解析守卫 (见 symbol_table.hpp MemberAccessTable)
    const MemberAccessTable* memberAccess_ = nullptr;
    std::map<std::string, int> ctorParams_;  // ai/084c: 类名 → Class_Initialize 形参个数
    // obj 为 Me / 类类型变量时解析出接收者类并裁决 Private 越界; 解析不出 → 静默放行 (v1)
    void checkMemberAccessGuard(const Expr& obj, const std::string& memberName, SourceLocation loc);
    // 泛型 (tB, G3): 调用点推断 (从模板登记表 AST 形参 + 延后点实参类型绑定)
    const GenRegistry* genReg_ = nullptr;
    const IfaceRegistry* ifaceReg_ = nullptr;  // Interface 契约 (tB, B02)
    const std::set<std::string>* typelibIfaces_ = nullptr;  // 已知 typelib 接口名 (账#305 #48刀)
    const ViaRegistry* viaReg_ = nullptr;      // 委托式实现 `Implements I Via m_h` (tB, B10)
    const ClassChainRegistry* clsreg_ = nullptr;  // 类继承链 (tB, B07b)
    std::vector<GenInstRequest> genericRequests_;
    bool tryBindGenericCall(DeferredXmodCallSite& site, GenInstRequest& reqOut);
    // 若 valueExpr 是 AddressOf 且 typeName 是委托: 解析目标过程、签名校验,
    // 通过则在 AddressOfExpr 上打委托标记并登记 cgen 桩生成需求.
    void bindDelegateAddressOf(const std::string& typeName, Expr& valueExpr, SourceLocation loc);

    // 标记符号为已引用
    void markReferenced(const std::string& name);

    // 检查未引用的符号 (Option Explicit时发出警告)
    void checkUnreferencedSymbols();

    // 注册内置对象、函数和常量
    void registerBuiltins();
    bool skipBuiltinRegistration_ = false;  // Driver 共享内建表时置位 (见 registerVb6Builtins)

    // 生成唯一内部名称
    static std::string makeInternalName(const std::string& prefix, const std::string& name);

    // P14.1.4: 将Optional参数的默认值AST表达式转换为C表达式字符串
    // 账 §56.43: isByVal —— ByVal Variant 的默认值必须**装箱** (vb6_VARIANT 是结构体,
    // 裸字面量赋不上, cl C2440: "'=' 无法从 int 转换为 vb6_VARIANT"; PD pdDictionary.c 258 /
    // pdSelection.c 155 两处都是 `Optional ByVal x As Variant = 0`)。装箱只在这一处做,
    // 调用点一律把 isByVal 传进来; ByRef Variant **不装箱** —— 它的调用点是
    // `&(vb6_VARIANT){...}` 复合字面量, C 只收常量。
    std::string evalOptionalDefault(ASTNode* defaultValue, Vb6Type paramType, bool isByVal = false);
};

} // namespace vb6c3
