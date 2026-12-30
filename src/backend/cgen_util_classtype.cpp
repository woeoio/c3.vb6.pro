#include "backend/cgen.hpp"
#include <algorithm>
#include <cctype>
#include <iostream>
#include <cstdio>
#include <cstdlib>
#include <functional>
#include <map>
#include "common/host_pseudo.hpp"  // b937: hostPseudoFixedRtlMethod (qualified host-pseudo method call params)
#include "semantics/interface_sig.hpp"  // 账 #305 新账 #489: ifaceSlotKeyNamed (legacy 槽键与 D2 同源的位主人)

namespace vb6c3 {

// --- cgen_util_classtype.cpp: 类/UDT 类型推断与字段 C 类型 ---


// G3: `Mod.Fn` 形态识别 —— 限定符是模块名 (跨模块 external 或本模块), Fn 是形参表
// 为空的 Function/PropertyGet。E1 (接收者返回类推断) 与 E2 (值上下文补 `()`) 共用。
const Symbol* CCodeGen::findModuleQualifiedNoArgFunction(const ASTNode& obj) const {
    if (obj.kind != ASTNodeKind::MemberAccessExpr) return nullptr;
    const auto& ma = static_cast<const MemberAccessExpr&>(obj);
    if (!ma.object || ma.object->kind != ASTNodeKind::IdentifierExpr) return nullptr;
    if (!symTab_.moduleScope()) return nullptr;
    const std::string modLower =
        Symbol::toLower(static_cast<const IdentifierExpr&>(*ma.object).name);
    const std::string memLower = Symbol::toLower(ma.memberName);
    for (const auto& [key, s] : symTab_.moduleScope()->symbols()) {
        if (!s || s->lowerName != memLower) continue;
        if (s->kind != SymbolKind::Function && s->kind != SymbolKind::PropertyGet) continue;
        if (!s->P().params.empty()) continue;
        const bool sameMod = !s->isExternal
            && Symbol::toLower(moduleName_) == modLower;
        const bool extMod = s->isExternal
            && Symbol::toLower(s->sourceModule) == modLower;
        if (sameMod || extMod) return s.get();
    }
    return nullptr;
}

// G4/M1: 调用点接收者类解析 (只服务形参表决策)。
// 第一步沿用 inferClassTypeOfExpr 的既有语义 (不改它一处); 它答不出时再问一张只在
// **设计期控件** 上有话可说的表: knownUserControlCtrlVars_ (控件名/控件数组基名 → .ctl 的
// VB_Name, 见 cgen_form_ctrl_registry.inc:41 —— 控件数组登记的就是数组基名，
// 所以 `ctlMany(1)` 的 callee 基名查得到类)。回答不出仍返回空串。
std::string CCodeGen::inferCallReceiverClassForParams(const ASTNode& obj) const {
    const std::string byClass = inferClassTypeOfExpr(obj);
    if (!byClass.empty()) return byClass;
    std::string recvLower;
    if (obj.kind == ASTNodeKind::IdentifierExpr) {
        recvLower = Symbol::toLower(static_cast<const IdentifierExpr&>(obj).name);
    } else if (obj.kind == ASTNodeKind::IndexOrCallExpr) {
        const auto& call = static_cast<const IndexOrCallExpr&>(obj);
        if (call.callee && call.callee->kind == ASTNodeKind::IdentifierExpr) {
            recvLower = Symbol::toLower(static_cast<const IdentifierExpr&>(*call.callee).name);
        } else if (call.callee && call.callee->kind == ASTNodeKind::MemberAccessExpr) {
            // P7.6b 姊妹路 (与 b705 cgen_expr_member_precheck 同一判据): Me 限定控件数组
            // `Me.Arr(i)` / 本窗体名.Arr(i)。此前只认裸名 Arr(i) (callee=IdentifierExpr)，
            // Me.Arr(i) 的 callee 是 MemberAccessExpr ⇒ 取不到控件数组名 ⇒ 类感知形参表
            // 采纳失败 ⇒ 落 class-unaware 兜底命中跨类同名 AddItem ⇒ 多补 Optional/_has_
            // ⇒ C2197 (PhotoDemon Toolpanel_Crop.frm:1400 Me.ddPreset(idxDropdown).AddItem)。
            const auto& qa = static_cast<const MemberAccessExpr&>(*call.callee);
            if (qa.object && knownControlArrays_.count(Symbol::toLower(qa.memberName))) {
                bool baseIsThisForm = (qa.object->kind == ASTNodeKind::MeExpr);
                if (qa.object->kind == ASTNodeKind::IdentifierExpr) {
                    const std::string baseLower =
                        Symbol::toLower(static_cast<const IdentifierExpr&>(*qa.object).name);
                    baseIsThisForm = (baseLower == "me" || baseLower == Symbol::toLower(moduleName_));
                }
                if (baseIsThisForm) recvLower = Symbol::toLower(qa.memberName);
            }
        }
    } else if (obj.kind == ASTNodeKind::MemberAccessExpr) {
        // 限定单枚控件接收者：`Me.chkAlignPixelGrid.AssignTooltip` / `Form.Ctrl.Method`。
        // 与 P7.6d 同一判据：只认本模块的 Me/UserControl/窗体名限定。不认这一形时
        // 形参表落到 class-unaware lookupModule，按同名成员（如 pdUCSupport.AssignTooltip）
        // 补缺省参数与 `_has_` 尾标志 ⇒ 实参个数与真实 UC 方法原型不一致 (C2197)。
        const auto& ma = static_cast<const MemberAccessExpr&>(obj);
        if (ma.object && ma.object->kind != ASTNodeKind::IndexOrCallExpr) {
            bool baseIsThisModule = (ma.object->kind == ASTNodeKind::MeExpr);
            if (ma.object->kind == ASTNodeKind::IdentifierExpr) {
                const std::string baseLower =
                    Symbol::toLower(static_cast<const IdentifierExpr&>(*ma.object).name);
                baseIsThisModule = (baseLower == "me" || baseLower == "usercontrol"
                                    || baseLower == Symbol::toLower(moduleName_)
                                    || (!knownFormName_.empty() && baseLower == knownFormName_));
            }
            if (baseIsThisModule) recvLower = Symbol::toLower(ma.memberName);
        }
    }
    if (recvLower.empty()) return "";
    auto it = knownUserControlCtrlVars_.find(recvLower);
    if (it == knownUserControlCtrlVars_.end()) return "";
    return it->second;
}

// G4/M1 闸: 唯一的类感知形参表采纳点。两道判据缺一不可 —— 接收者类答不出、或该类
// 没有这枚成员, 都交回 false, 调用方随即逐字回落原 lookupModule 兜底 (不静默、不改写)。
bool CCodeGen::tryAdoptReceiverClassParams(const ASTNode& recv,
                                           const std::string& member,
                                           std::vector<ParameterInfo>& outParams,
                                           bool& outBuiltin) const {
    // b937: an explicit host-pseudo receiver of a fixed zero-arg RTL method
    // (`UserControl.Refresh`, `UserControl.Cls`, `PropertyPage.Refresh`, ...) calls the
    // zero-parameter RTL helper, never the current class's same-named member. Return
    // "adopted" with an empty parameter list so callers skip the class-unaware
    // lookupModule fallback and emit the RTL call with no Optional padding.
    if (recv.kind == ASTNodeKind::IdentifierExpr) {
        const std::string recvLower =
            Symbol::toLower(static_cast<const IdentifierExpr&>(recv).name);
        if (hostPseudoIsObject(recvLower) && hostPseudoFixedZeroArgRtlMethod(recvLower, member)) {
            outParams.clear();
            outBuiltin = false;
            return true;
        }
    }
    const std::string recvCls = inferCallReceiverClassForParams(recv);
    if (recvCls.empty()) return false;
    // Fix 240b 同款方向闸: emit 侧把该成员解成 `prop_get_` 时, 形参表要取**读方向**那一份
    // (Get/Let 并存时 findClassMemberCallParams 实测交回 Let 表, 会把 Let 末参 Value 的
    // 默认值顶到 `_has_<param>` 上 ⇒ C2440)。
    if (resolveClassMemberCall(recvCls, member).find("_prop_get_") != std::string::npos) {
        std::vector<ParameterInfo> getParams;
        if (findClassMemberGetParams(recvCls, member, getParams)) {
            outParams = std::move(getParams);
            outBuiltin = false;
            return true;
        }
    }
    std::vector<ParameterInfo> callParams;
    bool callBuiltin = false;
    // C3-SENTINEL(g4-m1-gate): 唯一采纳点 —— 未命中即回落, 见 scripts/check_g4_receiver_class_gate.ps1
    if (!findClassMemberCallParams(recvCls, member, callParams, callBuiltin)) return false;
    outParams = std::move(callParams);
    outBuiltin = callBuiltin;
    return true;
}

// §43 (C2039 族②): `Mod.Fn(...)` —— 限定符是**标准模块**（.bas，不是类实例），Fn 是
// 带形参的 Function。返回值仍可以是项目类，链式访问 `Mod.Fn(x).Member` 的类型就是它。
// 与 findModuleQualifiedNoArgFunction 同一张表、同一匹配口径（external 的 sourceModule
// 或本模块名），只放开"形参表为空"这一条 —— 那一问服务的是 E1/E2 的值上下文补 `()`，
// 这里服务的是接收者类推断。
bool CCodeGen::isZeroArgValueCallable(const Symbol* fn) {
    return fn && (fn->kind == SymbolKind::Function || fn->kind == SymbolKind::PropertyGet);
}

const Symbol* CCodeGen::findModuleQualifiedFunction(const ASTNode& obj) const {
    if (obj.kind != ASTNodeKind::MemberAccessExpr) return nullptr;
    const auto& ma = static_cast<const MemberAccessExpr&>(obj);
    if (!ma.object || ma.object->kind != ASTNodeKind::IdentifierExpr) return nullptr;
    if (!symTab_.moduleScope()) return nullptr;
    const std::string modLower =
        Symbol::toLower(static_cast<const IdentifierExpr&>(*ma.object).name);
    const std::string memLower = Symbol::toLower(ma.memberName);
    for (const auto& [key, s] : symTab_.moduleScope()->symbols()) {
        if (!s || s->lowerName != memLower) continue;
        if (s->kind != SymbolKind::Function) continue;
        const bool sameMod = !s->isExternal
            && Symbol::toLower(moduleName_) == modLower;
        const bool extMod = s->isExternal
            && Symbol::toLower(s->sourceModule) == modLower;
        if (sameMod || extMod) return s.get();
    }
    return nullptr;
}

// §56.71: **UDT 动态数组成员、元素是工程类**的下标访问 (`With m_Cache(0) ... .items(0)`
// 或 `m_Cache(0).items(0)`) —— VB6 里这个表达式的类型就是元素类实例。
// 此前 inferClassTypeOfExpr 对两条形态都答空:
//   · With 尾: With 栈顶是 WithObjKind::Unknown (UDT), 上面那条只认 ClassInstance ⇒ 空;
//   · 成员链: baseClassName (宿主) 推不出类, 走不到 UDT 那条 (387-402 只在
//     MemberAccessExpr 那一 case 里, 不在 IndexOrCallExpr)。
// 答空的后果不是编译错, 而是**运行时**错: 接收者落 vb6_ComCall 晚绑定, 而
// Friend 成员不在 IDispatch 分派表 (getDispid 0x80020006) ⇒ 438。
// 实测 PhotoDemon pdSpriteSheet.cls:238 `.imgSpriteSheets(0).CreateFromExistingDIB`
// (Friend) —— 438 被吞后 sprite sheet 停在半初始化, 随后 error 94 / 堆损坏。
// 判据与 inferUdtTypeOfExpr 的 904/917 两条同源: 宿主 UDT 从 With 栈顶或成员链推,
// 成员必须经 resolveMemberArrayDecl 确认是**一维动态数组**, 元素类由 udtFieldObjCType
// 给 (项目类字段 → `vb6_cls_<canon>*`), 与 UDT 字段发射侧同一张表。
std::string CCodeGen::inferUdtDynArrayElemClass(const ASTNode& callee) const {
    std::string ownerUdt, memName;
    if (callee.kind == ASTNodeKind::WithMemberExpr) {
        if (withObjectInfoStack_.empty() || withObjectVars_.empty()) return "";
        // ClassInstance / COM 的 With 由既有分支处理, 这里只收 UDT 档。
        if (withObjectInfoStack_.back().kind != WithObjKind::Unknown) return "";
        auto it = knownUdtVars_.find(Symbol::toLower(withObjectVars_.back()));
        if (it == knownUdtVars_.end()) return "";
        ownerUdt = it->second;
        memName = static_cast<const WithMemberExpr&>(callee).memberName;
    } else if (callee.kind == ASTNodeKind::MemberAccessExpr) {
        auto& ma = static_cast<const MemberAccessExpr&>(callee);
        if (!ma.object) return "";
        ownerUdt = inferUdtTypeOfExpr(*ma.object);
        memName = ma.memberName;
    } else {
        return "";
    }
    if (ownerUdt.empty() || memName.empty()) return "";
    MemberArrayDecl mad;
    if (!resolveMemberArrayDecl(ownerUdt, std::string(), memName, mad)) return "";
    // arrayRank: UDT 成员的 () 声明在语义层常记 0 (等价一维)；>1 才是多维。
    if (!mad.ok || !mad.isDynamic || mad.arrayRank > 1) return "";
    const std::string fld = udtFieldObjCType(ownerUdt, Symbol::toLower(memName));
    static const std::string kClsP = "vb6_cls_";
    if (fld.size() <= kClsP.size() + 1 || fld.back() != '*'
        || fld.compare(0, kClsP.size(), kClsP) != 0) return "";
    return fld.substr(kClsP.size(), fld.size() - kClsP.size() - 1);
}

std::string CCodeGen::inferClassTypeOfExpr(const ASTNode& expr) const {
    switch (expr.kind) {
        case ASTNodeKind::IdentifierExpr: {
            // base case: 变量 → knownClassVars_
            auto& id = static_cast<const IdentifierExpr&>(expr);
            std::string lower = Symbol::toLower(id.name);
            // 账 #305 #408 (第八十九刀第五试): 本过程把这个名字声明成 As Object = 一枚裸对象指针, 不是任何工程类的实例。
            // 那张按名索引、全程不清空的表 (knownClassVars_) 会把另一个过程里同名形参或模块级声明的类答案漏过来
            // (实测: 成员读发成 Thing->Alpha 而 Thing 的 C 类型是 void* = cl C2223; 第八十八刀又把 TypeName(Thing)
            // 折成上一过程的类名常量), 而符号表那条退路会认下同名的模块级变量 —— 所以这一问排在这两问之前。
            if (procObjectFormals_.count(lower)) return "";
            auto it = knownClassVars_.find(lower);
            if (it != knownClassVars_.end()) return it->second;
            if (std::getenv("C3_DBG110") && lower == "usercontrol") {
                const Symbol* s2 = symTab_.lookup(id.name);
                std::fprintf(stderr, "[DBG110] inferClassTypeOfExpr(UserControl) mod=%s sym=%p kind=%d vtn=%s\n",
                             moduleName_.c_str(), (const void*)s2, s2 ? (int)s2->kind : -1,
                             s2 ? s2->variableTypeName.c_str() : "<null>");
            }
            // Fix 084g: 局部变量/参数声明为 As ClassName (如 Dim Response As cHttpServerResponse)
            // 不在 knownClassVars_ (跨模块类变量表) 中, 从符号表 variableTypeName 推断类名
            const Symbol* sym = symTab_.lookup(id.name);
            if (sym && (sym->kind == SymbolKind::Variable || sym->kind == SymbolKind::Parameter)
                && !sym->variableTypeName.empty()) {
                const Symbol* clsSym = symTab_.lookup(sym->variableTypeName);
                if (clsSym && clsSym->kind == SymbolKind::Class) {
                    return sym->variableTypeName;
                }
            }
            // Fix 084z-2: 当前模块的属性 (Property Get) 返回类 — 属性符号在模块
            // 作用域符号表中 (如 cTlsRemaster.pvSocket() As cTlsSocket). 无参属性
            // 可推断类实例, 用于 pvSocket.SyncReceiveArray(...) 的方法/形参签名解析
            // (否则 Fix 033 把属性名当模块名, 回退 lookupModule 命中 storageKey
            // 同名冲突的错误类 cWinsock.SyncReceiveArray → C2197 参数过多).
            if (sym && sym->kind == SymbolKind::PropertyGet && !sym->variableTypeName.empty()) {
                const Symbol* clsSym = symTab_.lookup(sym->variableTypeName);
                if (clsSym && clsSym->kind == SymbolKind::Class) {
                    return sym->variableTypeName;
                }
            }
            // Fix 218: 当前模块的**裸函数名 (返回项目类)** 也是一个类实例表达式 ——
            // 与 084g 的局部变量/参数、084z-2 的 PropertyGet 同档。VB6 里 `Fn.Member`
            // 中 Fn 是无参 Function 时, 语义就是 "(调用 Fn).Member", 接收者是这个
            // 函数**返回的那个对象**, 不是"模块 Fn"。
            //
            // 实测 ComCtlsDemo (两处 pattern 完全一致, 都是"影子访问器"惯用法):
            //   Builds/CoolBar/CbrBand.cls:44   Private Function ShadowCoolBar() As CoolBar
            //   Builds/CoolBar/CbrBand.cls:114  Caption = ShadowCoolBar.FBandCaption(PropID)
            //   Builds/ListView/LvwListItem.cls:52  Private Function ShadowListView() As ListView
            //   Builds/ListView/LvwListItem.cls:80  If ShadowListView.FListItemVerify(PropPtr, PropIndex) …
            // 修复前: Fix 083c (cgen_expr_member_class_module.inc) 只兜了 PropertyGet,
            // 于是这两处 inferClassTypeOfExpr 返回空 → 第 18-22 行的
            // `itClassVar.emplace` 不成立 → 落优先级3"模块名.方法名" → 接收者丢失,
            // 生成的 callee 里根本没有这个对象 (实测 CbrBand.c:110 发成
            // `vb6_CoolBar_prop_get_FBandCaption(me->PropID)`、LvwListItem.c:69 发成
            // `vb6_ListView_FListItemVerify(me->PropPtr, &(me->PropIndex))`) →
            // 下游 opt_pad 只补 `(void*)me` / com_bind 只前置部分实参 ⇒ C2198 参数太少
            // (an5.py 归因: "Friend 方法调用(可能缺 receiver)" 408 条, 是 MSVC 侧最大一族)。
            //
            // 修好之后 callee 是 `vb6_<Mod>_ShadowCoolBar((void*)me)` (值上下文发射,
            // 见本文件 path 上方 asCallCallee_ 的存取), 外层 com_bind 的 P6.5 拆分
            // (cgen_expr_call_com_bind.inc:859) 会自动把接收者前置进实参列表。
            //
            // 注意排除**当前过程自身**的函数名: 那是"引用函数名 = 引用返回值槽"
            // 的另一条语义 (Fix 084z-4 / cgen_expr_ident_dispatch.inc:118 已处理),
            // 在这里抢先命中会把 `vb6_ret_X` 槽再包一层, 属于另一条通路, 不动。
            if (sym && sym->kind == SymbolKind::Function && !sym->variableTypeName.empty()
                && !(currentProc_ && Symbol::toLower(currentProc_->name) == lower)) {
                const Symbol* clsSym = symTab_.lookup(sym->variableTypeName);
                if (clsSym && clsSym->kind == SymbolKind::Class) {
                    return sym->variableTypeName;
                }
            }
            // Fix <vbeclipse>: 上面符号表路径全落空时, 该标识符的名字**本身就是一个
            // 工程类** → 按该工程类推断 (VB6 语义: 工程内定义优先于宿主同名符号)。
            // 用 projectClassNameOf (driver 注入的工程类名表) 判, 而不是顺着符号表
            // 逐级查 Class/ComClass: 名字被同名符号占满时符号表根本查不到类。
            // ucPerspective.ctl `CreateFolder(ByRef Folder As Folder, ...)` 实测
            // symTab_.lookup("Folder") 两次都返回宿主同名 PropertyGet(kind=4) 而非
            // coclass (消费作用域里 "folder" 键是 ComClass, 名字被占满), 于是
            // Folder.Views / Folder.FolderId 整条跨模块属性链推不出类, With 块
            // className 留空 → 块内 .IsEmpty 套当前模块前缀 → vb6_ucPerspective_IsEmpty。
            // 放在最后: 局部变量/参数/属性各自的判定优先, 不会把与类同名的**局部
            // 变量**误当类 (已知局部走 knownClassVars_ 与 Variable/Parameter 分支)。
            // 表里没有的名字行为完全不变。
            //
            // ⚠ Fix <vbeclipse> rev7: 但**必须先排除"同名成员访问"**。
            // View.cls 里 `Property Get View() As Object` (返回窗体对象) 与类名 `View`
            // 同名 ⇒ 消费点 `l_View.View` 的 `.View` 段名字撞工程类表 ⇒ 整条链被推成
            // "vb6_cls_View 实例" ⇒ `With View.View` 把 tempType 定成 vb6_cls_View*,
            // 于是 `_vb6_with_2->hWnd` 按类字段发, 而 vb6_View_prop_get_View() 实际
            // 返回 void* (As Object) ⇒ 编译期 C2039 "hWnd 不是 vb6_cls_View 的成员"
            // ×216 (ucFolder.c/SubClass.c/modSubClass.bas 全线)。
            // 判据: 该标识符在**本模块**是个成员 (PropertyGet/PropertyLet/PropertySet/
            // 变量/参数) 时, 它的类型由**声明**决定, 与同名工程类无关 —— 名字撞车
            // 不是类型依据。已知局部在上面几条分支已处理, 到这里的是"跨模块成员 +
            // 名字撞类"这一种。
            {
                const Symbol* s2 = symTab_.lookup(id.name);
                if (s2 && (s2->kind == SymbolKind::PropertyGet
                           || s2->kind == SymbolKind::PropertyLet
                           || s2->kind == SymbolKind::PropertySet
                           || s2->kind == SymbolKind::Variable
                           || s2->kind == SymbolKind::Parameter)) {
                    // 有声明就看声明: 声明类型确实解析为项目类才返回类名, 否则返回空
                    // (交下游走 COM 晚绑定 —— As Object 的成员就该那样走)。
                    if (!s2->variableTypeName.empty()) {
                        const std::string projHit =
                            projectClassNameOf(s2->variableTypeName);
                        if (!projHit.empty()) return projHit;
                    }
                    return "";
                }
            }
            const std::string projClsVbe = projectClassNameOf(id.name);
            if (!projClsVbe.empty()) return projClsVbe;
            return "";
        }
        case ASTNodeKind::IndexOrCallExpr: {
            // recursive case: 类方法调用 obj.Method(args) → 返回类
            auto& call = static_cast<const IndexOrCallExpr&>(expr);
            if (!call.callee) return "";
            if (call.callee->kind == ASTNodeKind::IdentifierExpr) {
                // Fix 085c: 模块内裸函数调用返回类实例 (如 cAsyncSocket 内
                // pvToSocket(idx) As cAsyncSocket), 后续 .frNotifyGetHostByName(...)
                // 链式调用需要知道返回类以拆成 vb6_cAsyncSocket_frNotify...(this,...).
                // 此前仅支持 MemberAccessExpr/WithMemberExpr callee, 裸函数推断断链 →
                // 生成 (ret).Method(...) 非法字段访问 (C2039: 不是 vb6_cls_X 的成员).
                auto& id = static_cast<const IdentifierExpr&>(*call.callee);
                // Fix 192: **类数组元素** arr(i) — 元素类型是项目类时, arr(i) 本身就是
                // 一个类实例 (void* 槽里放的是 vb6_cls_X*), 后续 .Method/.Field 必须按
                // 该类解析。此前这里只查"裸函数调用返回类", 类数组元素漏掉 →
                // 接收者推断不出类 → 通用成员访问发 VB6_SA_AT(void*, arr, i).Move(...)
                // → MSVC C2224 "左侧必须具有结构/联合类型" (void* 取成员)。
                // 静态 `Dim s(1) As C` 与 `ReDim a(1) As C` 都踩同一处。
                // 先查数组表: 名字在 knownArrays_ 里就是下标访问, 不是函数调用。
                {
                    std::string arrLower = Symbol::toLower(id.name);
                    if (knownArrays_.count(arrLower)) {
                        auto itArr = arrayClassElemTypes_.find(arrLower);
                        if (itArr != arrayClassElemTypes_.end()) return itArr->second;
                    }
                }
                const Symbol* fn = symTab_.lookupModule(id.name);
                if (fn && fn->kind == SymbolKind::Function
                    && !fn->variableTypeName.empty()) {
                    const Symbol* clsSym = symTab_.lookupModule(fn->variableTypeName);
                    if (clsSym && clsSym->kind == SymbolKind::Class) return fn->variableTypeName;
                }
                return "";
            }
            if (call.callee->kind != ASTNodeKind::MemberAccessExpr
                && call.callee->kind != ASTNodeKind::WithMemberExpr) return "";
            // Fix 085b: With 块内方法链 .Data(...).CalculateCRC16(...) — callee 是
            // WithMemberExpr, 基类是 With 栈顶对象类, 不能按 MemberAccessExpr 解析
            // (否则 With 链方法在推断中断链, 生成 (ret).Method(...) 非法字段调用).
            if (call.callee->kind == ASTNodeKind::WithMemberExpr) {
                auto& wm = static_cast<const WithMemberExpr&>(*call.callee);
                if (withObjectInfoStack_.empty()) return "";
                const auto& winfo = withObjectInfoStack_.back();
                if (winfo.kind != WithObjKind::ClassInstance || winfo.className.empty())
                    return inferUdtDynArrayElemClass(*call.callee);
                const std::string wmColl242 = getClassMethodReturnType(winfo.className, wm.memberName);
                if (wmColl242.empty()) return "";
                // 账 #305 第二百四十八刀: `With .<集合>(i)` 与下面那条路的 `obj.<集合>(i)`
                //   是同一问 —— `(i)` 不是该属性的实参, 而是**返回的那个集合的默认成员
                //   Item** 的索引, 表达式的类是**元素类**, 不是集合类本身。
                //   Fix 242 只把这道闸加在 MemberAccessExpr 那条路上; With 这条路在
                //   `return getClassMethodReturnType(...)` 就提前交回集合类 ⇒ 同一份 VB6
                //   源码写成 With 块就退化成集合类, 写成本地变量链则正确。
                //   实测 ComCtlsDemo Builds/ToolBar/ToolBar.ctl:3518 `With .Buttons(i)`
                //   (ToolBar Prop Get Buttons() As TbrButtons; TbrButtons.Item As TbrButton)
                //   ⇒ 发成 `vb6_cls_TbrButtons* _vb6_with_N = (vb6_cls_TbrButtons*)
                //   vb6_TbrButtons_prop_get_Item(...)`, 块内 .Key/.Tag/.Caption/.Style/
                //   .Image/.ImageIndex/.ToolTipText/.Description/.Value/… 全按**集合类**找
                //   成员 ⇒ C2039 × 54 (ToolBar.c 5924-6028); 同形 TabStrip.ctl 的
                //   `With .Tabs(i)` ⇒ C2039 × 22 (TabStrip.c 3305-3319)。
                //   两道闸与 Fix 242 逐字同款: (a) 确实带索引; (b) 该成员在宿主类里无参。
                if (!call.positional.empty()) {
                    std::vector<ParameterInfo> wmParams242;
                    if (findClassMemberGetParams(winfo.className, wm.memberName, wmParams242)
                        && wmParams242.empty()) {
                        const std::string wmElem242 = getClassMethodReturnType(wmColl242, "Item");
                        if (!wmElem242.empty()) return wmElem242;
                    }
                }
                return wmColl242;
            }
            auto& ma = static_cast<const MemberAccessExpr&>(*call.callee);
            if (!ma.object) return "";
            // §56.71: 成员链形态的 UDT 动态数组成员下标 (`m_Cache(0).items(0)`) ——
            // 宿主 UDT 由 inferUdtTypeOfExpr 递归推，元素是项目类时表达式类型即该类。
            // 这一臂只在这种形状上答非空，其它成员访问原样落到下面的类方法链推断。
            if (const std::string elemCls71 = inferUdtDynArrayElemClass(*call.callee);
                !elemCls71.empty()) return elemCls71;
            // 递归推断对象表达式的类名
            std::string baseClassName = inferClassTypeOfExpr(*ma.object);
            if (baseClassName.empty()) {
                // §43 (C2039 族②): `Mod.Fn(x)` —— 限定符是**标准模块**（.bas），不是类实例，
                // 所以上一步必然答空；但 Fn 的返回类就是接收者类。此前直接 `return ""`，
                // 下游把 `.Member` 当结构体字段发 ⇒ `vb6_PDImages_GetImageByID(x).GetNumOfLayers`
                // ⇒ C2039 "'GetNumOfLayers': is not a member of 'vb6_cls_pdImage'"（整编实测 47 条，
                // 接收者全是 PDImages.GetImageByID/GetActiveImage 的链）。
                // 返回类校验沿用 getClassMethodReturnType 的同一口径（返回名必须真是项目 Class，
                // `As Object`/UDT/内置类型一律答空 ⇒ 链在此终止，交回 COM 路径）。
                if (ma.object->kind == ASTNodeKind::IdentifierExpr) {
                    const Symbol* fnSym43 = findModuleQualifiedFunction(*call.callee);
                    if (fnSym43 && !fnSym43->variableTypeName.empty()) {
                        // §56: 上一刀这里只走了 getClassMethodReturnType(模块名, 成员名),
                        // 而那条路的"同模块"匹配闸是 `isClassModule_`（第 563 行）——
                        // **标准模块自己**调用 `PDImages.GetImageByID(x)` 时
                        // isClassModule_=false、符号又不是 external ⇒ 恒查不到 ⇒ 返回空
                        // ⇒ 外层 `.Member` 落 `obj.member`（整编实测 PDImages.c
                        // `IsSuspended`/`EstimateRAMUsage`/`SuspendImage` ×9 C2039，
                        // 连带 Layers.bas 的 `MainSelection.GetCompositeBoundaryRect.Left`
                        // 整条链不解析 ×2）。返回类**直接**取符号上的 variableTypeName，
                        // 口径与 G3-E1 那一支（本文件 378-386 行）逐字同源。
                        const std::string projHit43 =
                            projectClassNameOf(fnSym43->variableTypeName);
                        if (!projHit43.empty()) return projHit43;
                        const Symbol* clsSym43 = symTab_.lookup(fnSym43->variableTypeName);
                        if (clsSym43 && clsSym43->kind == SymbolKind::Class)
                            return fnSym43->variableTypeName;
                    }
                    if (fnSym43) {
                        return getClassMethodReturnType(
                            static_cast<const IdentifierExpr&>(*ma.object).name, ma.memberName);
                    }
                }
                return "";
            }
            // 查找该方法的返回类型
            const std::string retCls242 = getClassMethodReturnType(baseClassName, ma.memberName);
            if (retCls242.empty()) return "";
            // Fix 242: `<集合>(i)` —— callee 是**无参属性**且返回项目集合类时, `(i)` 不是
            // 该属性的实参, 而是返回的那个集合的**默认成员** (VB_UserMemId = 0, VB6 集合
            // 惯例名 `Item`) 的索引; 表达式类型是**元素类**, 不是集合类本身.
            //
            // 实测 ComCtlsDemo Builds/ToolBar/ToolBar.ctl:4199
            //     With Button.ButtonMenus(i)
            //         If .Visible = True Then … .Separator … .Text … .Picture …
            //   TbrButton.cls:308  Property Get ButtonMenus() As TbrButtonMenus   (无参)
            //   TbrButtonMenus.cls:96 Property Get Item(ByVal Index As Variant) As TbrButtonMenu
            //                        (Attribute Item.VB_UserMemId = 0)
            // 修复前把 With 目标推成 vb6_cls_TbrButtonMenus*, 块内 .Visible/.Separator/
            // .Text/.Picture/.Enabled/.Checked 全按**集合类**找成员 ⇒ C2039×18.
            //
            // 两道闸, 都不命中就维持原返回值 (集合类), 既不劣化既有场景也不乱动
            // `obj.Method(args)` 这类"member 自己带参"的调用:
            //   (a) 确实带索引 (`call.positional` 非空);
            //   (b) member 在 base 类里是**无参**成员 (读方向形参表为空) — 带参属性/
            //       方法走不到这里, `(i)` 就该是它自己的实参, 返回类型仍是 member 的返回类.
            // 元素类取不出 (Item 返回非项目类) 时同样回退.
            if (!call.positional.empty()) {
                std::vector<ParameterInfo> collParams242;
                if (findClassMemberGetParams(baseClassName, ma.memberName, collParams242)
                    && collParams242.empty()) {
                    const std::string elemCls242 = getClassMethodReturnType(retCls242, "Item");
                    if (!elemCls242.empty()) return elemCls242;
                }
            }
            return retCls242;
        }
        // Fix 037: MeExpr → 类模块内 me 即当前类
        case ASTNodeKind::MeExpr: {
            if (isClassModule_) return moduleName_;
            return "";
        }
        // Fix 037b: MemberAccessExpr → 递归推断 object 的类类型, 再从
        // classTypedFieldMap_ 查找字段的类类型 (仅项目类字段, 非 COM).
        // 用于链式访问 ctx.Request.QueryString(idx) 中 Request 的类型推断:
        //   ctx (cHttpServerContext) → Request (cHttpServerRequest) → QueryString (COM:Dictionary)
        case ASTNodeKind::MemberAccessExpr: {
            auto& ma = static_cast<const MemberAccessExpr&>(expr);
            if (!ma.object) return "";
            std::string baseClassName = inferClassTypeOfExpr(*ma.object);
            if (baseClassName.empty()) {
                // C2197 §56.29: 接收者是 **UDT 值 / UDT 数组元素**时
                // (`m_ImageCache(i).spriteNames.GetString(...)`), inferClassTypeOfExpr
                // 推不出类 (元素是 UDT), 但成员的 C 类型 `vb6_cls_<X>*` 已是事实 ——
                // 问同一枚 udtFieldObjCType, 否则外层调用落裸名表借到别模块同名过程
                // (PD #9 pdSpriteSheet.c:264 一族)。与 With 分支同一判据。
                const std::string baseUdtCU = inferUdtTypeOfExpr(*ma.object);
                if (!baseUdtCU.empty()) {
                    const std::string fldCM = udtFieldObjCType(
                        baseUdtCU, Symbol::toLower(ma.memberName));
                    static const std::string kClsPM = "vb6_cls_";
                    if (fldCM.size() > kClsPM.size() + 1 && fldCM.back() == '*'
                        && fldCM.compare(0, kClsPM.size(), kClsPM) == 0) {
                        return fldCM.substr(kClsPM.size(), fldCM.size() - kClsPM.size() - 1);
                    }
                }
                // G3-E1: **模块限定无参函数**当接收者 —— `Mod.Fn.Member` 的语义是
                //   `(调用 Fn).Member`, 表达式的类是 Fn 的返回类, 不是"模块 Mod"。
                //   此前这里只认 `inferClassTypeOfExpr(object)` (对象本身是类实例);
                //   限定符是**标准模块名**时该问返回空 ⇒ 外层 `.Member` 落
                //   `obj + "." + member` (实测 PhotoDemon `PDImages.GetActiveImage` /
                //   `GetNumOfLayers` 一族 C2039)。与 Fix 218 (裸函数名, 同文件上一个
                //   分支) 同一语义, 只是多了一层模块限定符; 只认**形参表为空**的
                //   Function/PropertyGet, 且返回类型必须是工程类 —— 带参函数在 VB6 里
                //   无括号引用是编译错误, 不在本刀范围。
                if (const Symbol* fnSym = findModuleQualifiedNoArgFunction(expr)) {
                    if (!fnSym->variableTypeName.empty()) {
                        const std::string projHit =
                            projectClassNameOf(fnSym->variableTypeName);
                        if (!projHit.empty()) return projHit;
                        const Symbol* clsSym = symTab_.lookup(fnSym->variableTypeName);
                        if (clsSym && clsSym->kind == SymbolKind::Class)
                            return fnSym->variableTypeName;
                    }
                }
                return "";
            }
            if (classTypedFieldMap_) {
                auto it = classTypedFieldMap_->find(baseClassName);
                if (it != classTypedFieldMap_->end()) {
                    std::string memLower = Symbol::toLower(ma.memberName);
                    auto itF = it->second.find(memLower);
                    if (itF != it->second.end()) {
                        // 仅返回项目类字段类型 (COM: 前缀的不是项目类)
                        if (itF->second.compare(0, 4, "COM:") == 0) return "";
                        return itF->second;
                    }
                }
            }
            // Fix 084z: 属性 Get 回退 — 成员是属性(返回类实例)而非数据字段时
            // (如 pvSocket 是 cTlsReMaster 的 Property Get, 不在字段表中),
            // 用 getClassMethodReturnType 推断返回类. 否则调用方类型推断失败
            // → fallback 到错误类解析参数, 生成 C2197/C2198 (参数过多/过少:
            // SyncReceiveArray 声明6参却按 cWinsock 的12参展开, Connect 声明
            // 11参却按 cWinsock 的5参展开).
            return getClassMethodReturnType(baseClassName, ma.memberName);
        }
        // Fix 037: WithMemberExpr → 当前 With 块 tempVar 的类类型 (仅 ClassInstance kind)
        case ASTNodeKind::WithMemberExpr: {
            if (withObjectInfoStack_.empty() || withObjectVars_.empty()) return "";
            const auto& info = withObjectInfoStack_.back();
            if (info.kind == WithObjKind::ClassInstance && !info.className.empty()) {
                // Fix 090s: .X 若是 With 目标类的 typed 项目类字段 (如
                // With HttpSvr: .Router.Reg → .Router 字段 As cHttpServerRouter),
                // 返回字段的类, 供外层 .Reg/.Encode 等成员/方法按字段类解析
                // (findClassMemberCallParams/resolveClassMemberCall 用对类, 否则
                // 形参表空 → .Router.Reg "Test" 实参全丢 C2198). 与 MemberAccessExpr
                // 分支 (classTypedFieldMap_ 查询) 对齐.
                auto& wmRef = static_cast<const WithMemberExpr&>(expr);
                if (classTypedFieldMap_) {
                    auto it = classTypedFieldMap_->find(info.className);
                    if (it != classTypedFieldMap_->end()) {
                        std::string memLower = Symbol::toLower(wmRef.memberName);
                        auto itF = it->second.find(memLower);
                        if (itF != it->second.end()) {
                            // COM:/void* 字段 (COM: 前缀) 不是项目类 → 返回空让外层
                            // 走 COM dispatch; 项目类字段返回类名
                            if (itF->second.compare(0, 4, "COM:") == 0) return "";
                            return itF->second;
                        }
                    }
                }
                // Fix <vbeclipse>: .X 是 With 目标类的属性(返回项目类)而非字段/
                // 标量 (ucPerspective.ctl `With l_ucFolder` 内 `.Views.IsEmpty`,
                // Views 是 Property Get 返回 List 类) → 用返回类推断, 否则外层
                // .IsEmpty/.Count/.Item 落到类兜底 `->` 字段 → C2039 / Item 乱绑
                // (vb6_ucFolder_prop_get_Views->Item(...)). getClassMethodReturnType
                // 仅对真实项目 Class 返回类名 (String/Long 属性返回 ""), 对纯字段
                // /标量属性维持 info.className 原行为 (Fix 085b 语义不变).
                {
                    std::string retClsFromProp =
                        getClassMethodReturnType(info.className, wmRef.memberName);
                    if (!retClsFromProp.empty()) return retClsFromProp;
                }
                // Fix 246: `.X` 是**返回 As Object/Variant 的成员**时, 它本身是后期绑定
                // 对象, 成员链必须走 COM —— 不能继续沿用 With 目标类。
                // 实测 ComCtlsDemo ToolBar.ctl:4199 `With Button.ButtonMenus(i)` 块内
                // `.Picture.Handle` / `.Picture.Type`: TbrButtonMenu.cls:137
                // `Property Get Picture() As IPictureDisp` (C 侧 void*)。修复前把
                // `.Picture` 推成 vb6_cls_TbrButtonMenu* ⇒ `.Handle` 发成
                // `vb6_TbrButtonMenu_prop_get_Picture(x)->Handle` → C2223×6 (ToolBar.c
                // 7147/7151/7153/7198/7202/7204)。返回空让下游按后期绑定发
                // vb6_ComGetProp(<prop_get_Picture(x)>, L"Handle")。
                if (classMemberReturnsAsObject(info.className, wmRef.memberName)) return "";
                // .X 非数据字段 (方法/属性等) → 维持原行为: With 目标类自身
                // (Fix 085b 在调用链推断处对 callee=WithMemberExpr 已按方法返回类
                // 特判, 此处不做方法返回类型推断以免误伤 String/Long 属性场景)
                return info.className;
            }
            // C2197 §56.29: `With <UDT>` 块内的 `.类字段.方法(...)` —— UDT 成员声明成
            // `As <工程类>` 时 (pdMDTag.DB_StackIDs As pdStringStack), 此前这一形推不出类,
            // 外层调用落裸名表借到别模块的同名过程 (pdSerialize.GetString 3 参) ⇒ 多补
            // 缺省实参 (PD #9 68 行 / 17 站)。判据与 udtFieldCTypeOfTarget 同源:
            // 只认 UDT (Unknown) 档, 且该字段的 C 类型确为 `vb6_cls_<X>*` 才答类名。
            if (info.kind == WithObjKind::Unknown) {
                auto itU = knownUdtVars_.find(Symbol::toLower(withObjectVars_.back()));
                if (itU != knownUdtVars_.end()) {
                    const std::string fldCU = udtFieldObjCType(
                        itU->second,
                        Symbol::toLower(static_cast<const WithMemberExpr&>(expr).memberName));
                    static const std::string kClsP = "vb6_cls_";
                    if (fldCU.size() > kClsP.size() + 1 && fldCU.back() == '*'
                        && fldCU.compare(0, kClsP.size(), kClsP) == 0) {
                        return fldCU.substr(kClsP.size(), fldCU.size() - kClsP.size() - 1);
                    }
                }
            }
            return "";
        }
        default:
            return "";
    }
}


// 账 #305 §B221/#449 (§B222): 「这枚表达式的值是不是接口视图薄指针」的唯一主人。
// 两条既有答案拼起来用，不新写第三份判据：按名那张表 (knownIvrefVars_，B04/B05 一直
// 用它) 答裸标识符；类型名问句 (inferClassTypeOfExpr) 答调用/属性表达式，再过一道
// ivrefCType —— 非空即「这个名字是新式接口」，也就是值本身就是 vb6_ivref_<I>*，
// 而不是 vb6_cls_<C> 实例。命中时接口名交给调用点去取槽表 (ivLookupIface)。
std::string CCodeGen::ifaceViewOfExpr(const ASTNode& expr) {
    if (expr.kind == ASTNodeKind::IdentifierExpr) {
        auto itIv = knownIvrefVars_.find(
            Symbol::toLower(static_cast<const IdentifierExpr&>(expr).name));
        if (itIv != knownIvrefVars_.end()) return itIv->second;
    }
    if (expr.kind == ASTNodeKind::IndexOrCallExpr) {
        // 返回工程内接口的调用 (`MakeDirect()`)：Fix 218 那一条只认**裸函数名**，而形①③
        // 递进来的是带括号的调用，所以这一档要自己问符号表的返回类型 —— 与
        // cgen_setlet_set_prop.inc 里 Fix 215b 那段现取现用的口径同一张表，不另立拼法。
        const auto& call221 = static_cast<const IndexOrCallExpr&>(expr);
        if (call221.callee && call221.callee->kind == ASTNodeKind::IdentifierExpr) {
            const std::string nm221 =
                static_cast<const IdentifierExpr&>(*call221.callee).name;
            const Symbol* fs221 = symTab_.lookupModule(nm221);
            if (!fs221) fs221 = symTab_.lookup(nm221);
            if (fs221 && (fs221->kind == SymbolKind::Function
                          || fs221->kind == SymbolKind::PropertyGet)
                && !fs221->variableTypeName.empty()
                && !ivrefCType(fs221->variableTypeName).empty()) {
                return fs221->variableTypeName;
            }
        }
        // 账 #305 (R4 收口): 接收者是**类成员属性**的那一形 (`h.OwnView`，解析器把零实参属性
        // 读也铸成 IndexOrCallExpr)。按接收者的类问成员返回类型, 只有当返回类型是 canonical
        // 视图时才认 (与上面形①③同一条判据: ivrefCType 非空)。此前这一形落到
        // inferClassTypeOfExpr 的类兜底, 答成宿主类 (实测 n=[H2947]) ⇒ `.Has` 按类实例发。
        if (call221.callee && call221.callee->kind == ASTNodeKind::MemberAccessExpr) {
            const auto& maC221 = static_cast<const MemberAccessExpr&>(*call221.callee);
            if (maC221.object) {
                const std::string baseC221 = inferClassTypeOfExpr(*maC221.object);
                if (!baseC221.empty()) {
                    const std::string retC221 =
                        getClassMethodReturnType(baseC221, maC221.memberName);
                    if (!retC221.empty() && !ivrefCType(retC221).empty()) return retC221;
                }
            }
        }
    }
    if (expr.kind == ASTNodeKind::WithMemberExpr) {
        // 账 #305 (R4 收口): `With <类实例>: .View.Has` 里 `.View` 是 WithMemberExpr
        // (无 object, 基类在 With 栈上)。成员返回 canonical 视图时认这一形 ——
        // 此前落到 inferClassTypeOfExpr 的 With 类兜底 (答成宿主类 H2947) ⇒ `.Has`
        // 按类实例发 `vb6_<I>_Has((void*)<视图>)`, 恒 0 (k2947-k 实测)。
        if (!withObjectInfoStack_.empty()) {
            const WithObjInfo& wiW = withObjectInfoStack_.back();
            if (wiW.kind == WithObjKind::ClassInstance && !wiW.className.empty()) {
                const std::string retW = getClassMethodReturnType(
                    wiW.className, static_cast<const WithMemberExpr&>(expr).memberName);
                if (!retW.empty() && !ivrefCType(retW).empty()) return retW;
            }
        }
    }
    std::string n = inferClassTypeOfExpr(expr);
    if (n.empty()) return std::string();
    return ivrefCType(n).empty() ? std::string() : n;
}

// 账 #305 §B218 第一百六十五刀: 「这一格槽装的是不是 legacy 那一档接口视图」的唯一问句
// (名册 = knownIfaceVars_，由 cgen_decl_var.cpp / cgen_localdecl.cpp / 三处形参登记共同写入)。
// 为什么需要单独一问: 视图那一档的 C 值是**一枚值结构体** vb6_iface_<I> { vtbl, obj }，
// 而工程类那一位主人只会写 `vb6_cls_<类名>* 旧 = 目标;` —— 它拿到的是左值的**声明类型名**，
// 接口名也照样答得出，于是铸出一枚声明侧从没造过的 `vb6_cls_<接口名>` (实测 = cl C2440，
// #407 那十二形全撞在这一发上)。视图那一档的覆写/置空本就有自己的形状 (wrap / ReleaseObject)，
// 站点问这一句落空才归工程类那位主人管，别再长第三种答案。
// 账 #305 新账 #471 (第一百七十四刀): 名册那一问从此有**带名字**的那一档 —— For Each 那一站要拿
// 接口名去拼「按运行期类名选中那一枚 wrap」的发码 (`legacyIfaceViewFromFn`)，而名字与 bool 必须
// 出自同一次查表：上面那句问句从此是这一句的投影 (count → find，答案同源、名单还是那一张)。
// 账 #305 第二百一十五刀 (字段档): 与**新式**那一位主人 `slotIvrefViewName` (第二百一十刀) 同一条
// 补档 —— 类模块里裸写的字段成员读/成员写，站在那儿拿到的是**发射文本** `me-><字段>`，名册那一问
// 只查裸名就永远问不中 (实测 legacy 那族字段槽四张脸: 读 = 结构体进 helper 首槽 C2172 / 装填 =
// 裸拷贝实例指针 C2440 / 工厂初始化 = `me->m_lv = NULL` C2440 / 置空落哪一档都问不中同一张表)。
// 只剥 `me->` **一层**前缀，且尾巴必须在名册里 (名册只由 `As <legacy 接口>` 的声明写入) ⇒ 普通类
// 字段、局部同名、以及 `me->me->` 那种不可能的形状都不可能被我这条答成视图。
std::string CCodeGen::slotLegacyIfaceViewName(const std::string& nameLower) const {
    auto it = knownIfaceVars_.find(nameLower);
    if (it != knownIfaceVars_.end()) return it->second;
    static const std::string mePre = "me->";
    if (nameLower.size() > mePre.size() && nameLower.compare(0, mePre.size(), mePre) == 0) {
        auto itF = knownIfaceVars_.find(nameLower.substr(mePre.size()));
        if (itF != knownIfaceVars_.end()) return itF->second;
    }
    return std::string();
}

bool CCodeGen::slotIsLegacyIfaceView(const std::string& nameLower) const {
    return !slotLegacyIfaceViewName(nameLower).empty();
}

// 账 #305 第二百一十七刀: 「一枚**值结构体槽**怎么清成空」那一发的唯一主人。
// 为什么要有主人: 这一族的 C 值是 `vb6_iface_<I> { vtbl, obj }` (不是指针)，所以「空」没有 NULL
// 这一形 —— 站点从前各自发 `= NULL` (cl C2440，类工厂字段初始化实测) 或把结构体的**地址**交给
// `vb6_ReleaseObject(void**)` (置空那一站实测 = 它读的首字段是一张函数指针表，判据
// vb6_ComIsDispatchable 要看表后第 5/6 槽，答案取决于那张表后面挨着什么)。两档都归这一处 =
// 整枚槽零化 (与同一条腿里 UDT 字段那一支同形，第一百八十八刀 `cTypeIsValueAggregate` 认那一档)。
// 视图是**借来的** (第 166/174 刀定的口径: wrap 不 AddRef) ⇒ 清槽不退旧，也不许顺手 Release。
void CCodeGen::emitValueStructSlotClear(const std::string& slotExpr,
                                        const std::string& note) {
    std::string line = "memset(&" + slotExpr + ", 0, sizeof(" + slotExpr + "));";
    if (!note.empty()) line += "  /* " + note + " */";
    c_.emitLine(line);
}

// 账 #305 新账 #407 / §B190 第一百七十一刀: 「这一枚表达式是不是视图值、装箱该发哪一句」。
// 名单还是第一百六十五刀那一张 (knownIfaceVars_)，这里只是它在**装箱**这一维的投影；
// 不是视图就交空串，让站点按它原来的路走 —— 别在这一处发明第二种答案。
// .obj 就是视图里那枚裸实例指针 (vb6_iface_<I> { vtbl, obj })，也是 _New 登记进表的那个值。
std::string CCodeGen::legacyViewBoxExpr(const ASTNode* expr, const std::string& cExpr) const {
    if (!expr || expr->kind != ASTNodeKind::IdentifierExpr || cExpr.empty()) return std::string();
    // 同一枚 AST 可能被连问两站 (wrapVariantValue 之后 boxToVariant 还问一次)。第二次的 cExpr
    // 已经是槽文本, 再套一层就是自套 ⇒ 「这段文本是不是一枚槽」也问既有那一位主人。
    if (cExprIsVariantCarrier(cExpr)) return std::string();
    const auto& id = static_cast<const IdentifierExpr&>(*expr);
    if (!slotIsLegacyIfaceView(Symbol::toLower(id.name))) return std::string();
    return "vb6_VariantFromProjectInstance((void*)(" + cExpr + ").obj)";
}

// 账 #305 (R4 收口): 上面那一站的**新式**那一档。R4 去掉 `VB_Creatable` 闸之后, 可创建的
// 空体接口类也进 ivreg_, 同一枚 `Dim v As IK172` 的 C 值从值结构体 (`vb6_iface_<I>`) 变成
// 薄指针 (`vb6_ivref_<I>*`, 没有 `.obj` / `.vtbl` 两格)。装箱站不认这一档就把
// `vb6_ivref_<I>**` 当 `vb6_VARIANT*` 交出去 —— k172_viewarg 站E 实测: 编得过, VarType
// 读成 46832 (把指针的低 16 位当 vt)。身份仍按指针问, 与 legacy 那一臂同一句答案;
// 哪一枚是视图只问既有主人 ifaceViewOfExpr, 不在这里另立名单。
std::string CCodeGen::ivrefViewBoxExpr(ASTNode* expr, const std::string& cExpr) {
    if (!expr || cExpr.empty()) return std::string();
    if (cExprIsVariantCarrier(cExpr)) return std::string();
    if (ifaceViewOfExpr(*expr).empty()) return std::string();
    return "vb6_VariantFromProjectInstance((void*)(" + cExpr + "))";
}

// 账 #305 新账 #471 站D (第一百七十五刀): 「接收者是一枚视图，它的方法那一发怎么发」收成一处。
// 从前这一发只在表达式路现场拼 (P6.4)，语句路（不写括号的零实参那一形）直接落 `vb6_ComCall(视图, …)`
// —— 整枚结构体进 `void*` 槽 = cl C2172（探针实测，外部真语料 24 行 / 去重 8 份文件）。
// 是不是视图只问名册那一位主人（同一次查表），站点只许问、不许自己拼形状。
// 带实参那两形（`x.M 5` / `x.M(5)`）本就由表达式路收尾 ⇒ 本刀接的是**第二条消费路**。
std::string CCodeGen::legacyViewCallExpr(const std::string& objExpr, const std::string& memberName,
                                         const std::vector<std::string>& args) const {
    if (objExpr.empty() || slotLegacyIfaceViewName(Symbol::toLower(objExpr)).empty()) {
        return std::string();
    }
    std::string argsStr;
    for (size_t i = 0; i < args.size(); i++) {
        if (i > 0) argsStr += ", ";
        argsStr += args[i];
    }
    std::string call = objExpr + ".vtbl->" + cIdent(memberName) + "(" + objExpr + ".obj";
    if (!argsStr.empty()) call += ", " + argsStr;
    return call + ")";
}

// 账 #305 新账 #474 站F (第一百七十八刀): 「接收者是一枚视图，它的**属性读**那一发怎么发」。
// 站点从前只认 IDispatch：视图是值结构体，塞进 helper 首枚 `void*` 槽 = cl C2172 (With 内外同红，
// 外部真语料 读 25 处)。形状仍交回上一行那位主人 (`legacyViewCallExpr`) —— 零实参的 Property Get
// 与零实参的方法在本族的表里本来就是同一发；这里只补两问:
//   ① 这一席槽是不是**读**那一档: 键按 D2 带档 (`get_`/`put_`/`putref_`，新账 #489 之后
//      legacy 与登记那族同源)，读者只问 `get_` 那一档 ⇒ Let/Set 的席位根本不会被选中;
//      仍额外挡掉 `void` / 带实参 / `void*`(对象档的引用计数口径没读数) 三种形;
//   ② 这一档的 C 类型与**站点本来要发的那一发**同型吗: 不同型就换不了访问路
//      (换算与所有权是站点按目标档已经 baked 进去的)，比的是文本 ⇒ 拿唯一那位 switch 现拼一份来比。
std::string CCodeGen::legacyViewGetterReadExpr(const std::string& objExpr,
                                               const std::string& memberName,
                                               const std::string& lateCall) {
    if (objExpr.empty() || lateCall.empty()) return std::string();
    const std::string ifaceName = slotLegacyIfaceViewName(Symbol::toLower(objExpr));
    if (ifaceName.empty()) return std::string();
    // 键带档 (账 #489 之后 legacy 的 Get 席位是 `get_<成员名>`) => 读者问的是读那一档的键。
    const std::string want = ifaceSlotKeyNamed(Symbol::toLower(memberName),
                                               ASTNodeKind::PropertyDecl, ProcKind::PropertyGet);
    for (const LegacyIfaceSlot& s : legacyIfaceSlots(ifaceName)) {
        if (s.slotKey != want) continue;
        if (s.retType == "void" || !s.params.empty()) return std::string();
        // 第一百八十七刀: 对象档 getter (`Property Get Owner() As Object`) —— 槽里那一席的
        // C 返回就是 `void*`, 晚绑定那一发是 `vb6_ComGetObjectProp(视图, …)` (那条路把值结构体
        // 塞进首枚 `void*` 槽 ⇒ cl C2172)。判据 = 目标就是那一发；换回读槽后所有权口径与
        // **普通类**那条路逐字一致 (`o = vb6_H_prop_get_Own(h)` = 纯赋值, 不 AddRef)。
        if (s.retType == "void*") {
            if (lateCall.rfind("vb6_ComGetObjectProp(", 0) != 0) return std::string();
            return legacyViewCallExpr(objExpr, s.field, std::vector<std::string>());
        }
        if (comGetterExprForRetCType(s.retType, objExpr, memberName) != lateCall) return std::string();
        return legacyViewCallExpr(objExpr, s.field, std::vector<std::string>());
    }
    return std::string();
}


// 账 #305 新账 #474 站F (写侧; 前置 = 新账 #489 那一席 `put_` 的键): 「接收者是一枚视图，
// 它的**属性写**那一发怎么发」。病灶 = 站点按「接收者的类名」现场拼
// `vb6_<接口名>_prop_let_<成员>(视图, 值)` —— 视图是值结构体 `vb6_iface_<I>`，而那一发的首枚形参
// 是 `vb6_cls_<I>*` ⇒ cl **C2440**「无法从 `vb6_iface_<I>` 转换为 `vb6_cls_<I> *`」(两台同红、没有 exe)。
// 与读侧同规, 三问都不自己长答案:
//   ① 这枚接收者在名册里是视图吗 (问读侧同一把名册钥匙, 只查一次表);
//   ② 那一席是**写**那一档吗 (键 = `ifaceSlotKeyNamed(裸名, PropertyDecl, setKind)`，
//      `retType == "void"`; setKind 由站点交进来 —— Let 与 Set 是同一问的两档，
//      第一百八十五刀起 `Set <视图>.<属性> = …` (putref_) 也走这一枚，不再落 ComSetRef);
//   ③ 站点为自己那一发算好的**目标档** (写方向末形参的 C 类型) 与那一席的形参声明同型吗 ——
//      形参必须恰好一枚 (`params` 里不许再有第二格) 且类型逐字节相同, 不合就交空串。
// 形状那一头仍交回上一位的 `legacyViewCallExpr` (本函数是它的第四位消费者), 站点一枚都不拼。
// 第一百八十六刀: 槽形参串 (`", int32_t i, BSTR v"`) 的**唯一**解析口 —— 前缀实参那两问
// (条数 / 末段类型) 与只读查询共用它, 免得「几枚形参」与「末段是什么档」各抄一遍。
static std::vector<std::string> ivSetterParamDecls(const std::string& params) {
    // 串以 ", " 起头 ⇒ 先切出一段空串, 跳过它; 之后每段形如 " int32_t i"。
    std::vector<std::string> out;
    size_t i = 0;
    while (i < params.size()) {
        const size_t j = params.find(',', i);
        std::string one = (j == std::string::npos) ? params.substr(i) : params.substr(i, j - i);
        if (!one.empty()) out.push_back(one);
        if (j == std::string::npos) break;
        i = j + 1;
    }
    return out;
}
static std::string ivSetterLastCTypeOf(const std::string& params, size_t prefixCount) {
    const std::vector<std::string> decls = ivSetterParamDecls(params);
    if (decls.size() != prefixCount + 1) return std::string();
    std::string last = decls.back();
    if (!last.empty() && last[0] == ' ') last = last.substr(1);
    const size_t sp = last.find(' ');
    return (sp == std::string::npos) ? last : last.substr(0, sp);
}

std::string CCodeGen::legacyViewSetterCallExpr(const std::string& objExpr, const std::string& memberName,
                                               const std::string& valExpr,
                                               const std::string& wantParamCType,
                                               ProcKind setKind,
                                               const std::vector<std::string>& prefixArgs) {
    if (objExpr.empty() || valExpr.empty() || wantParamCType.empty()) return std::string();
    const std::string ifaceName = slotLegacyIfaceViewName(Symbol::toLower(objExpr));
    if (ifaceName.empty()) return std::string();
    const std::string want = ifaceSlotKeyNamed(Symbol::toLower(memberName),
                                               ASTNodeKind::PropertyDecl, setKind);
    for (const LegacyIfaceSlot& s : legacyIfaceSlots(ifaceName)) {
        if (s.slotKey != want) continue;
        if (s.retType != "void") return std::string();
        if (ivSetterLastCTypeOf(s.params, prefixArgs.size()) != wantParamCType) return std::string();
        std::vector<std::string> callArgs = prefixArgs;
        callArgs.push_back(valExpr);
        return legacyViewCallExpr(objExpr, s.field, callArgs);
    }
    return std::string();
}

std::string CCodeGen::legacyViewSetterLastParamCType(const std::string& objExpr,
                                                     const std::string& memberName,
                                                     ProcKind setKind,
                                                     size_t argCount) {
    const std::string ifaceName = slotLegacyIfaceViewName(Symbol::toLower(objExpr));
    if (ifaceName.empty()) return std::string();
    const std::string want = ifaceSlotKeyNamed(Symbol::toLower(memberName),
                                               ASTNodeKind::PropertyDecl, setKind);
    for (const LegacyIfaceSlot& s : legacyIfaceSlots(ifaceName)) {
        if (s.slotKey != want) continue;
        if (s.retType != "void") return std::string();
        return ivSetterLastCTypeOf(s.params, argCount);
    }
    return std::string();
}


// Fix 219: Variant 载体判定 —— 见 cgen_helpers.inc 的声明注释。
bool CCodeGen::isVariantCarrierExpr(const std::string& cExpr) const {
    return isVariantSlot(cExpr, nullptr) || cExpr.rfind("vb6_List_", 0) == 0;  // P1.3: ast 不可得 (cExpr 为形参)
}

// Fix 219: Variant 载体上的成员访问 = 后期绑定的属性读。
std::string CCodeGen::lateBoundReadOnVariantCarrier(const std::string& carrierExpr,
                                                    const std::string& memberName) const {
    return std::string("vb6_VariantFromComResult(vb6_ComGetProp(vb6_VariantToObjectVal(")
         + carrierExpr + "), L\"" + memberName + "\"))";
}



// §56.38 F2: 类成员返回工程 UDT 的唯一判据.
// 成员返回类型先问符号表的 variableTypeName (语义层已把返回类型名写在那一格),
// 落空再问 Class 符号自身的 memberReturnTypes (storageKey 撞名时的回退, 与
// getClassMethodReturnType 的 Fix 015 同源)。两条都要求最终能解析出
// UserDefinedType 符号 —— 返回类/标量/接口的一律交回空串, 不能当 UDT 用。
std::string CCodeGen::udtReturnOfClassMember(const std::string& clsC,
                                             const std::string& memberName) const {
    if (clsC.empty() || memberName.empty()) return "";
    const std::string memLowerC = Symbol::toLower(memberName);
    const std::string clsLowerC = Symbol::toLower(clsC);
    std::string retNameC;
    for (const auto& [kC, sC] : symTab_.moduleScope()->symbols()) {
        if (sC->lowerName != memLowerC) continue;
        if (sC->kind != SymbolKind::Function
            && sC->kind != SymbolKind::PropertyGet) continue;
        const bool mC = sC->isExternal
            ? Symbol::toLower(sC->sourceModule) == clsLowerC
            : (isClassModule_
               && Symbol::toLower(moduleName_) == clsLowerC);
        if (mC && !sC->variableTypeName.empty()) {
            retNameC = sC->variableTypeName;
            break;
        }
    }
    if (retNameC.empty()) {
        for (const auto& [kC, sC] : symTab_.moduleScope()->symbols()) {
            if (sC->kind != SymbolKind::Class) continue;
            const bool mC = sC->isExternal
                ? Symbol::toLower(sC->sourceModule) == clsLowerC
                : (isClassModule_
                   && Symbol::toLower(moduleName_) == clsLowerC);
            if (!mC) continue;
            auto itR = sC->P().memberReturnTypes.find(memLowerC);
            if (itR != sC->P().memberReturnTypes.end())
                retNameC = itR->second;
            break;
        }
    }
    if (retNameC.empty()) return "";
    Symbol* udtC = lookupTypeSymbol(retNameC);
    if (udtC && udtC->kind == SymbolKind::UserDefinedType)
        return "vb6_type_" + cIdent(retNameC);
    return "";
}

// Fix 037: 递归推断表达式的 UDT C 类型标识符 (如 "vb6_type_UcsBuffer").
// 支持 IdentifierExpr (knownUdtVars_ 直查) 和 MemberAccessExpr (嵌套 UDT 字段递归).
// 返回空串表示非 UDT 表达式.
std::string CCodeGen::inferUdtTypeOfExpr(const ASTNode& expr) const {
    switch (expr.kind) {
        case ASTNodeKind::IdentifierExpr: {
            auto& id = static_cast<const IdentifierExpr&>(expr);
            std::string lower = Symbol::toLower(id.name);
            auto it = knownUdtVars_.find(lower);
            if (it != knownUdtVars_.end()) return it->second;
            // Fix 090j: 函数体内函数名标识符 = 本函数返回对象 (VB6: Function
            // pvVfsOpen As ZipVfsType 内写 pvVfsOpen.BufferArray, 即返回 UDT 的
            // 字段). 与发射层 Fix 084z-4/088d (函数名→类返回对象) 及注册层
            // Fix 090i (vb6_ret_X → knownUdtVars_) 对称: 推断层必须把 "函数名"
            // 映射到返回 UDT 类型, 否则字段类型推断落空 → 字段整体按 Unknown:
            // Variant 字段被当函数 (SourceFileInfo(3) → C2064)、LongPtr 字段被
            // Variant 化 (BufferPtr = BufferBase → VariantToLong → C2440),
            // As Any 实参把 Variant 字段强转指针 (C2440) — cZipArchive VFS 簇.
            if (currentProc_ && !currentReturnCType_.empty()
                && currentReturnCType_.rfind("vb6_type_", 0) == 0
                && lower == Symbol::toLower(currentProc_->name)) {
                return currentReturnCType_;
            }
            // §56.38 F2: 裸名**零参调用不写括号** (`GUID_NULL` / `m_FillOutline.GetPathBoundariesF`
            // 的实参位) 在 AST 里就是 IdentifierExpr —— 下面 IndexOrCallExpr 那条 (§56.30)
            // 走不到, 于是外层按非 UDT 落 `(intptr_t)(vb6_type_X)` 兜底 (WIC.c 415/432 的
            // C2440)。判据与那条同一张表: 模块作用域里的 Function/PropertyGet、无参、返回
            // 类型能解析成工程 UDT。VB6 里零参调用本来就必须无参, 所以这条不会误伤带参函数。
            if (const Symbol* fnSymF2 = symTab_.lookupModule(id.name)) {
                if ((fnSymF2->kind == SymbolKind::Function
                     || fnSymF2->kind == SymbolKind::PropertyGet)
                    && fnSymF2->P().params.empty()
                    && !fnSymF2->variableTypeName.empty()) {
                    const Symbol* udtSymF2 = lookupTypeSymbol(fnSymF2->variableTypeName);
                    if (udtSymF2 && udtSymF2->kind == SymbolKind::UserDefinedType)
                        return "vb6_type_" + cIdent(fnSymF2->variableTypeName);
                }
            }
            return "";
        }
        // Fix 081i: IndexOrCallExpr — UDT数组元素访问 arr(idx).field
        // 查 arrayUdtElemTypes_ 获取数组元素UDT类型
        case ASTNodeKind::IndexOrCallExpr: {
            auto& call = static_cast<const IndexOrCallExpr&>(expr);
            if (call.callee && call.callee->kind == ASTNodeKind::IdentifierExpr) {
                auto& id = static_cast<const IdentifierExpr&>(*call.callee);
                std::string lower = Symbol::toLower(id.name);
                auto it = arrayUdtElemTypes_.find(lower);
                if (it != arrayUdtElemTypes_.end()) return it->second;
                // 直接调用的**函数返回 UDT** — VarPtr(Str2Guid(...)) 这类取临时地址的站点。
                // semantic_analyzer_decl 已把返回类型名写进 variableTypeName (与变量同一格)。
                Symbol* fnSym = symTab_.lookupModule(id.name);
                if (fnSym && fnSym->kind == SymbolKind::Function && !fnSym->variableTypeName.empty()) {
                    Symbol* udtSym = lookupTypeSymbol(fnSym->variableTypeName);
                    if (udtSym && udtSym->kind == SymbolKind::UserDefinedType)
                        return "vb6_type_" + cIdent(fnSym->variableTypeName);
                }
            }
            // Fix 110c: UDT 数组的**成员**数组 — m_Serie(i).Rects(j).
            // callee 是 MemberAccessExpr(父对象, 成员名), 成员本身是 UDT 数组
            // (如 tSerie.Rects() As RectL) → 元素类型 = 成员的 UDT 类型.
            // 递归推断 callee 的 UDT 类型即可 (tSerie → Rects → RectL).
            if (call.callee && call.callee->kind == ASTNodeKind::MemberAccessExpr) {
                std::string elemUdt = inferUdtTypeOfExpr(*call.callee);
                if (!elemUdt.empty()) return elemUdt;
            }
            // Fix 110s: With 块内的成员 UDT 数组 — With .Rects(j).
            // callee 是 WithMemberExpr (当前 With 对象的字段), 字段本身是 UDT 数组
            // (如 tSerie.Rects() As RectF) → 元素类型 = 字段的 UDT 类型.
            // 此前只处理 MemberAccessExpr, WithMemberExpr 落空 → With 临时变量退化为
            // void* → `(void*)VB6_SA_AT(vb6_type_RectF, ...)` C2440 (ucTreeMaps.c 1878).
            if (call.callee && call.callee->kind == ASTNodeKind::WithMemberExpr) {
                std::string elemUdt = inferUdtTypeOfExpr(*call.callee);
                if (!elemUdt.empty()) return elemUdt;
            }
            // C2440 §56.27: `Mod.Fn(...)` —— 限定符是标准模块名、Fn 是返回工程 UDT 的
            // Function。上面 804 那条只认裸名 callee, 于是
            // `c_add(b(j), ComplexNumbers.c_mul(a(j), b(j)))` 的**第二枚实参**落
            // intptr_t 兜底 ⇒ `(intptr_t)(struct)` C2440 (PhotoDemon
            // Filters_Area.c 3673…、FormDroste.c 1044…、Drawing.c 1248/1378)。
            // 与 G3/§43 的 findModuleQualifiedFunction 同一张表、同一匹配口径。
            if (call.callee && call.callee->kind == ASTNodeKind::MemberAccessExpr) {
                const Symbol* fnSymQ = findModuleQualifiedFunction(*call.callee);
                if (fnSymQ && !fnSymQ->variableTypeName.empty()) {
                    Symbol* udtSymQ = lookupTypeSymbol(fnSymQ->variableTypeName);
                    if (udtSymQ && udtSymQ->kind == SymbolKind::UserDefinedType)
                        return "vb6_type_" + cIdent(fnSymQ->variableTypeName);
                }
            }
            // C2440 §56.30: `obj.Method()` 返回工程 UDT 作 ByRef 实参 ——
            // `m_BrushFill.SetBoundaryRect m_PolylineShape.GetPathBoundariesF()`
            // (pdPSPShape `RectF`)。§56.27 那条只认 `Mod.Fn`; 类方法返回的 UDT
            // 走类成员那两张表 (Function 符号的 variableTypeName / Class 符号的
            // memberReturnTypes)。推断落空 ⇒ intptr_t 兜底 `(intptr_t)(struct)`
            // (pdPSPShape.c 483/506、pdCompositor.c、WIC.c、pdPalette.c 一族)。
            if (call.callee && call.callee->kind == ASTNodeKind::MemberAccessExpr) {
                auto& maC = static_cast<const MemberAccessExpr&>(*call.callee);
                const std::string clsC = maC.object
                    ? inferClassTypeOfExpr(*maC.object) : std::string();
                if (!clsC.empty()) {
                    const std::string udtC = udtReturnOfClassMember(clsC, maC.memberName);
                    if (!udtC.empty()) return udtC;
                }
            }
            return "";
        }
        case ASTNodeKind::MemberAccessExpr: {
            auto& ma = static_cast<const MemberAccessExpr&>(expr);
            if (!ma.object) return "";
            // 递归推断父对象的 UDT 类型
            std::string parentUdtCType = inferUdtTypeOfExpr(*ma.object);
            // parentUdtCType 形如 "vb6_type_UcsBuffer", 剥前缀得到 UDT 名
            const std::string prefix = "vb6_type_";
            if (!parentUdtCType.empty()
                && parentUdtCType.size() > prefix.size()
                && parentUdtCType.compare(0, prefix.size(), prefix) == 0) {
                std::string udtName = parentUdtCType.substr(prefix.size());
                Symbol* udtSym = lookupTypeSymbol(udtName);
                if (udtSym && udtSym->kind == SymbolKind::UserDefinedType) {
                    std::string memLower = Symbol::toLower(ma.memberName);
                    for (auto& mi : udtSym->udtMembers) {
                        if (Symbol::toLower(mi.name) == memLower) {
                            // 若该成员本身是 UDT (typeRefName 非空且能查到 UserDefinedType 符号)
                            if (!mi.typeRefName.empty()) {
                                Symbol* refSym = lookupTypeSymbol(mi.typeRefName);
                                if (refSym && refSym->kind == SymbolKind::UserDefinedType) {
                                    return "vb6_type_" + cIdent(mi.typeRefName);
                                }
                            }
                            return "";  // 成员是标量/数组, 不是嵌套 UDT
                        }
                    }
                }
            }
            // 账 §56.40: 工程类的成员若是 **UDT 数组**, 这一格以前答空 ——
            // 父对象不是 UDT 变量 (它是类实例), 上面那条递归自然落空; 于是
            // `me->m_Entries(0).dItem` (UDT 元素 + 声明为 Variant 的成员) 这一族
            // 的**宿主类型**推不出来 ⇒ 字段那一问 (inferUdtFieldVb6Type) 够不着 ⇒
            // 「这枚表达式是不是整只 Variant 槽」答否 ⇒ 读腿不套 vb6_VariantToString
            // ⇒ C2440 (PhotoDemon pdDictionary.c 239/248: dItem As Variant 读进
            // String 变量)。答案由 resolveMemberArrayDecl 给 —— 分配侧与访问侧同档
            // (账 #305 §B154), 不另开第二张表。
            if (ma.object) {
                const std::string cls476 = inferClassTypeOfExpr(*ma.object);
                if (!cls476.empty()) {
                    MemberArrayDecl mad476;
                    if (resolveMemberArrayDecl(std::string(), cls476, ma.memberName, mad476)
                        && mad476.isUdt && !mad476.elemCType.empty()) {
                        return mad476.elemCType;
                    }
                }
            }
            // §56.38 F2: 上面那条只认"父对象是 UDT 的字段"。`obj.Member` 这种
            // **零参调用不写括号**的写法（VB6 合法）在 AST 里也是 MemberAccessExpr，
            // Member 是返回工程 UDT 的 Function/PropertyGet ⇒ 旧路径答空 ⇒
            // With 目标落 `(void*)` + ComGetProp（Drawing.c 1248/1378）、ByRef UDT
            // 实参落 `(intptr_t)(struct)`（Tools_Crop/Tools_Fill 一族）。判据与
            // IndexOrCallExpr 那条 (§56.30) 同一枚 udtReturnOfClassMember。
            {
                const std::string clsF2 = inferClassTypeOfExpr(*ma.object);
                if (!clsF2.empty()) {
                    const std::string udtF2 = udtReturnOfClassMember(clsF2, ma.memberName);
                    if (!udtF2.empty()) return udtF2;
                }
            }
            // `Mod.Fn` 形态（限定符是标准模块名）：与 §56.27 / G3 同一张表。
            if (const Symbol* fnQF2 = findModuleQualifiedFunction(expr)) {
                if (!fnQF2->variableTypeName.empty()) {
                    const Symbol* udtQF2 = lookupTypeSymbol(fnQF2->variableTypeName);
                    if (udtQF2 && udtQF2->kind == SymbolKind::UserDefinedType)
                        return "vb6_type_" + cIdent(fnQF2->variableTypeName);
                }
            }
            return "";
        }
        // Fix 037: WithMemberExpr → 当前 With 块 tempVar 的 UDT 类型递归.
        // With 块临时变量 (_vb6_with_N) 已被 cgen_stmt.cpp 注册到 knownUdtVars_
        // (仅 WithObjKind::Unknown — UDT — 才注册). 若 tempVar 不是 UDT (ClassInstance/
        // COMObject 等其他 kind), 此处返回空串.
        // 递归: .member 即 With 块 UDT 的某字段; 若该字段本身是嵌套 UDT (typeRefName
        // 在符号表中查到 UserDefinedType), 返回 "vb6_type_<memberUdtName>".
        // 例: With uCtx (UcsTlsContext) 内的 .DecrBuffer (UcsBuffer) → 返回
        // "vb6_type_UcsBuffer"; 让外层 .DecrBuffer.Data(0) 的 IndexOrCallExpr 能
        // 在 UcsBuffer 的 udtMembers 中找到 Data (动态数组成员) 并生成 VB6_SA_AT.
        case ASTNodeKind::WithMemberExpr: {
            if (withObjectInfoStack_.empty() || withObjectVars_.empty()) return "";
            const auto& info = withObjectInfoStack_.back();
            if (info.kind != WithObjKind::Unknown) return "";  // 仅 UDT
            const std::string& tempVar = withObjectVars_.back();
            std::string tempLower = Symbol::toLower(tempVar);
            auto it = knownUdtVars_.find(tempLower);
            if (it == knownUdtVars_.end()) return "";
            const std::string parentUdtCType = it->second;
            const std::string prefix = "vb6_type_";
            if (parentUdtCType.size() <= prefix.size()
                || parentUdtCType.compare(0, prefix.size(), prefix) != 0) return "";
            std::string udtName = parentUdtCType.substr(prefix.size());
            Symbol* udtSym = lookupTypeSymbol(udtName);
            if (!udtSym || udtSym->kind != SymbolKind::UserDefinedType) return "";
            auto& wm = static_cast<const WithMemberExpr&>(expr);
            std::string memLower = Symbol::toLower(wm.memberName);
            for (auto& mi : udtSym->udtMembers) {
                if (Symbol::toLower(mi.name) == memLower) {
                    if (!mi.typeRefName.empty()) {
                        Symbol* refSym = lookupTypeSymbol(mi.typeRefName);
                        if (refSym && refSym->kind == SymbolKind::UserDefinedType) {
                            return "vb6_type_" + cIdent(mi.typeRefName);
                        }
                    }
                    return "";
                }
            }
            return "";
        }
        default:
            return "";
    }
}


// Fix 084n: 推断 target 是否为 UDT 字段链, 是则返回字段 Vb6Type, 否则 Unknown.
// 供赋值语句 (cgen_stmt) 将 Variant RHS 转换为目标字段类型.
// ⚠ 账 #261 订正头注释: 这里**从来没带过 Array 标志** —— 语义层把数组成员记在
// `mi.isArrayDynamic` / `mi.arraySize` 上 (semantic_analyzer_decl_type.cpp:130-136),
// `mi.type` 存的是**元素**档。所以"`Data() As Byte` 这个字段"答出来就是 Byte。
// 想知道这一槽是不是数组本体 (拿标量检查套它会 error 6: 实测 VbQRCodegen 的
// `.Data = baData` 被包成 `vb6_ChkByte(指针)` ⇒ 启动期 Unhandled VB6 Error #6)，
// 由 outIsArray 在**同一趟** udtMembers 走查里带回 —— 不开第二张表、不再抄一遍查表。
Vb6Type CCodeGen::inferUdtFieldVb6Type(const ASTNode* target, bool* outIsArray) const {
    if (outIsArray) *outIsArray = false;
    if (!target) return Vb6Type::Unknown;
    std::string memName;
    if (target->kind == ASTNodeKind::MemberAccessExpr) {
        auto& ma = static_cast<const MemberAccessExpr&>(*target);
        if (inferUdtTypeOfExpr(*ma.object).empty()) return Vb6Type::Unknown;
        memName = ma.memberName;
    } else if (target->kind == ASTNodeKind::WithMemberExpr) {
        if (withObjectInfoStack_.empty() || withObjectVars_.empty()) return Vb6Type::Unknown;
        const auto& info = withObjectInfoStack_.back();
        if (info.kind != WithObjKind::Unknown) return Vb6Type::Unknown;  // 仅 UDT
        auto& wm = static_cast<const WithMemberExpr&>(*target);
        memName = wm.memberName;
    } else {
        return Vb6Type::Unknown;
    }
    if (memName.empty()) return Vb6Type::Unknown;

    // 解析对象 UDT C 类型
    std::string udtCType;
    if (target->kind == ASTNodeKind::MemberAccessExpr) {
        auto& ma = static_cast<const MemberAccessExpr&>(*target);
        udtCType = inferUdtTypeOfExpr(*ma.object);
    } else {
        const std::string& tempVar = withObjectVars_.back();
        auto it = knownUdtVars_.find(Symbol::toLower(tempVar));
        if (it == knownUdtVars_.end()) return Vb6Type::Unknown;
        udtCType = it->second;
    }
    const std::string prefix = "vb6_type_";
    if (udtCType.size() <= prefix.size() || udtCType.compare(0, prefix.size(), prefix) != 0)
        return Vb6Type::Unknown;
    std::string udtName = udtCType.substr(prefix.size());
    // 账 #478: 类型名与变量同名时 (`Private Rect As Rect`) `lookupModule` 先命中**变量**
    // (SymbolKind::Variable) ⇒ 整个 UDT 字段分支落空: `Rect.Left = 7 / 2` 发成裸存
    // (C 截断得 3), 真 VB6 走取整得 4。改问 lookupTypeSymbol —— 它内含 `$ty` 回退与
    // 按 kind 的模块/本地查找, 是同名遮蔽下唯一能拿到 UserDefinedType 的那条路。
    Symbol* udtSym = lookupTypeSymbol(udtName);
    if (!udtSym || udtSym->kind != SymbolKind::UserDefinedType) return Vb6Type::Unknown;
    std::string memLower = Symbol::toLower(memName);
    for (auto& mi : udtSym->udtMembers) {
        if (Symbol::toLower(mi.name) == memLower) {
            if (outIsArray) *outIsArray = (mi.isArrayDynamic || mi.arraySize > 0);
            // 账 §56.59（C2440 桶 G）: 枚举型成员在 C 侧是 int32_t（mapTypeRef 同口径），
            // 但语义层把未知 typeRef 折成 Variant 并存下 typeRefName。这里若原样答
            // Variant，Select 主语会按整枚槽承载，裸 int32_t 初始化 ⇒ C2440
            // （PhotoDemon FormMetadata 2568/2735）。与 cgen_util_comwrite 的枚举形参
            // 同一判据（Variant + EnumType ⇒ Long）。
            if (mi.type == Vb6Type::Variant && !mi.typeRefName.empty()) {
                Symbol* enumMem = symTab_.lookup(mi.typeRefName);
                if (!enumMem) enumMem = symTab_.lookupModule(mi.typeRefName);
                if (enumMem && enumMem->kind == SymbolKind::EnumType)
                    return Vb6Type::Long;
            }
            return mi.type;
        }
    }
    return Vb6Type::Unknown;
}

// 账 #262: 定长成员数组的下标折算 —— 秩在这里，层数就只在这里定。
// 发码形态是 C 的多维数组 (`float M[5][5]`)，所以每层一个括号、步长归 C 算，
// 不需要另开一张"每行几格"的表 (那张表迟早和 cgen_decl.cpp 的折尺寸分家)。
// 账 #477: **VB6 多维数组是列主序** (SAFEARRAY 惯例: 第一维最快变, 见
// vb6_SafeArrayND_Offset 的 stride 递推), 而 C 多维数组是行主序 —— 直接
// `field[i][j]` 会把 `.M(0,4)` 写进 C 的第 4 格而不是 VB6 的第 20 格。给 GDI+
// 这类"按声明形状吃裸内存"的 API 时整张矩阵会被转置 (uc12 心形色矩阵的
// 平移列落到被丢弃的第 5 列 ⇒ 上色静默失效, 品红退化成纯黑)。声明侧已按
// 列主序发 (cgen_decl.cpp 同级反向), 这里下标同样反向: `field[j][i]`。
std::string CCodeGen::udtFixedMemberIndex(const std::string& fieldExpr,
                                          const std::vector<ExprPtr>& args, int32_t rank) {
    int32_t layers = rank < 1 ? 1 : rank;
    std::vector<std::string> idxs;
    idxs.reserve((size_t)layers);
    for (int32_t k = 0; k < layers; k++) {
        std::string idx;
        if (k < (int32_t)args.size() && args[k]) {
            emitExpr(*args[k]);   // ⚠ emitExpr 覆写 lastExpr_，每层当场取走
            idx = std::move(lastExpr_);
            if (idx.empty()) idx = "0";   // 空表达式不发 `field[]`
        } else {
            idx = "0";            // 缺的那层 (含省略实参): 给一个确定的在范围内的格子 (VB6 此处报下标越界)
        }
        idxs.push_back(std::move(idx));
    }
    std::string out = fieldExpr;
    for (int32_t k = layers - 1; k >= 0; k--) out += "[" + idxs[(size_t)k] + "]";
    return out;
}

std::string CCodeGen::udtDynMemberIndex(const std::string& elemCType,
                                        const std::string& fieldExpr,
                                        const std::vector<ExprPtr>& args) {
    // C3-SENTINEL(g4-udt-member-nd): UDT 动态数组成员下标的**唯一**发码出口。
    // 秩 = 实参个数：1 = VB6_SA_AT（存量形状不许动），2/3/>=4 = VB6_SA_ND_AT2/AT3/ATN。
    // member 站与 With 站 (含 With 类成员那一臂) 都只调这里 —— 谁再自己拼一层 VB6_SA_*，
    // 秩就会各自演化（§38 之前正是两站各写死一维，秩 2 全落空 ⇒ C2064 + 同站 C2197）。
    std::vector<std::string> idxs;
    idxs.reserve(args.size());
    for (size_t k = 0; k < args.size(); k++) {
        if (!args[k]) continue;
        emitExpr(*args[k]);   // ⚠ emitExpr 覆写 lastExpr_，每枚下标当场取走
        // 秩 1 保持存量形状 (裸表达式进 VB6_SA_AT)；秩 >=2 是这一刀新开的路，按变量路
        // 同一口径把 Variant 下标转 Long (VB6_SA_ND_AT* 的形参是 int32_t)。
        if (args.size() == 1) idxs.push_back(std::move(lastExpr_));
        else idxs.push_back(toLongIfVariant(std::move(lastExpr_), args[k].get()));
    }
    if (idxs.empty()) return fieldExpr;   // 调用方应走"整数组"那支；这里只兜底
    if (idxs.size() == 1) {
        return "VB6_SA_AT(" + elemCType + ", " + fieldExpr + ", " + idxs[0] + ")";
    }
    // 动态数组字段的 C 声明恒为 vb6_SafeArray1D*，ReDim 后可能是 ND ⇒ 与变量路同样强转。
    const std::string ndArr = "(vb6_SafeArrayND*)" + fieldExpr;
    if (idxs.size() == 2) {
        return "VB6_SA_ND_AT2(" + elemCType + ", " + ndArr + ", " + idxs[0] + ", " + idxs[1] + ")";
    }
    if (idxs.size() == 3) {
        return "VB6_SA_ND_AT3(" + elemCType + ", " + ndArr + ", " + idxs[0] + ", " + idxs[1]
             + ", " + idxs[2] + ")";
    }
    // 秩 >=4: 秩数与**全部**下标一次交全 (与变量路 VB6_SA_ND_ATN 同形；最外层那对括号
    // 不是装饰 —— 预处理器按顶层逗号切宏实参)。
    return "VB6_SA_ND_ATN(" + elemCType + ", " + ndArr + ", " + std::to_string(idxs.size())
         + ndAtnSubscriptArg(idxs);
}

// A7 收口: `VB6_SA_ND_ATN` 的下标实参 (含最外层那对括号) 的唯一拼法。变量路
// (cgen_expr_call_prelude.inc) 与 UDT 动态成员路 (上面 udtDynMemberIndex) 都只调这里。
// 两条路各拼一遍的后果是实测过的: 少一层括号 ⇒ cl C4002 "VB6_SA_ND_ATN 参数过多"。
std::string CCodeGen::ndAtnSubscriptArg(const std::vector<std::string>& idxExprs) const {
    std::string idxList;
    for (size_t d = 0; d < idxExprs.size(); d++) {
        if (d) idxList += ", ";
        idxList += "(int32_t)(" + idxExprs[d] + ")";
    }
    // 末尾两枚右括号: 第一枚收复合字面量的外层括号, 第二枚收 VB6_SA_ND_ATN( 本身 ——
    // 两枚都在这里出, 调用方只做字符串拼接 (归并时曾漏掉收宏的那一枚: 全语料 33 处
    // 秩 >=4 站点少一个 ')' 而未编译, 形状门按字符串哈希当场照出)。
    return ", ((const int32_t[]){" + idxList + "}))";
}

// <vbeclipse> <VBFlexGridDemo>: 返回左值 UDT 字段的**声明类型名** (`mi.typeRefName`)。
// 空串 = 无声明类型 (真 Variant 槽), 非空 = 声明了具体类型 (Object/接口/类/UDT)。
// 与 Set-RHS 装箱 guard 配套 —— VTableHandle.bas `Set VTableIPAOData.OriginalIOleIPAO = This`
// 一条, 字段声明 `As OLEGuids.IOleInPlaceActiveObject`, TLB 命中的 caller 侧
// resolveTypeRef 把 mi.type 兜底成 Variant (同 arg_emit Fix 210 那条同源问题), 若
// 装箱就发出 `field = vb6_VariantFromValue(This)` → 字段是 typed ptr 收 VARIANT →
// C2440。用**声明名**做判据: 只要非空, 这条槽就不是 Variant 容器。
std::string CCodeGen::canonicalUdtMemberName(const std::string& udtCType,
                                             const std::string& memberName) const {
    const std::string prefix = "vb6_type_";
    if (memberName.empty() || udtCType.size() <= prefix.size()
        || udtCType.compare(0, prefix.size(), prefix) != 0)
        return memberName;
    Symbol* udtSym = lookupTypeSymbol(udtCType.substr(prefix.size()));
    if (!udtSym || udtSym->kind != SymbolKind::UserDefinedType) return memberName;
    const std::string memLower = Symbol::toLower(memberName);
    for (const auto& mi : udtSym->udtMembers) {
        if (Symbol::toLower(mi.name) == memLower) return mi.name;
    }
    return memberName;
}

std::string CCodeGen::udtFieldTypeRefNameOfTarget(const ASTNode* target) const {
    if (!target) return std::string();
    std::string udtCType, memName;
    if (target->kind == ASTNodeKind::MemberAccessExpr) {
        auto& ma = static_cast<const MemberAccessExpr&>(*target);
        if (!ma.object) return std::string();
        udtCType = inferUdtTypeOfExpr(*ma.object);
        memName = ma.memberName;
    } else if (target->kind == ASTNodeKind::WithMemberExpr) {
        if (withObjectInfoStack_.empty() || withObjectVars_.empty()) return std::string();
        const auto& info = withObjectInfoStack_.back();
        if (info.kind != WithObjKind::Unknown) return std::string();
        memName = static_cast<const WithMemberExpr&>(*target).memberName;
        auto it = knownUdtVars_.find(Symbol::toLower(withObjectVars_.back()));
        if (it == knownUdtVars_.end()) return std::string();
        udtCType = it->second;
    } else {
        return std::string();
    }
    const std::string prefix = "vb6_type_";
    if (memName.empty() || udtCType.size() <= prefix.size()
        || udtCType.compare(0, prefix.size(), prefix) != 0)
        return std::string();
    std::string udtName = udtCType.substr(prefix.size());
    Symbol* udtSym = lookupTypeSymbol(udtName);
    if (!udtSym || udtSym->kind != SymbolKind::UserDefinedType) return std::string();
    std::string memLower = Symbol::toLower(memName);
    for (auto& mi : udtSym->udtMembers) {
        if (Symbol::toLower(mi.name) == memLower) return mi.typeRefName;
    }
    return std::string();
}


// ai/022 B08f-1 (D37): 与上一条走同一条 UDT 解析路, 但返回字段在 **C 里的对象类型**
// (`vb6_cls_X*` / `void*` / "" = 不是对象字段或推不出)。为什么不直接改 inferUdtFieldVb6Type
// 的返回值: `As <项目类>` 的 UDT 成员在语义层就是 Variant，而 Vb6Type::Variant 另有消费者
// （实参打包、Let 赋值语义），改它等于同时改那几处行为。这里要回答的问题只有一个 ——
// "这个左值到底是不是 Variant 容器" —— 那只有字段的真实 C 类型说了算。
std::string CCodeGen::udtFieldCTypeOfTarget(const ASTNode* target) const {
    if (!target) return std::string();
    std::string udtCType, memName;
    if (target->kind == ASTNodeKind::MemberAccessExpr) {
        auto& ma = static_cast<const MemberAccessExpr&>(*target);
        if (!ma.object) return std::string();
        udtCType = inferUdtTypeOfExpr(*ma.object);
        memName = ma.memberName;
    } else if (target->kind == ASTNodeKind::WithMemberExpr) {
        if (withObjectInfoStack_.empty() || withObjectVars_.empty()) return std::string();
        const auto& info = withObjectInfoStack_.back();
        if (info.kind != WithObjKind::Unknown) return std::string();  // 仅 UDT
        memName = static_cast<const WithMemberExpr&>(*target).memberName;
        auto it = knownUdtVars_.find(Symbol::toLower(withObjectVars_.back()));
        if (it == knownUdtVars_.end()) return std::string();
        udtCType = it->second;
    } else {
        return std::string();
    }
    const std::string prefix = "vb6_type_";
    if (memName.empty() || udtCType.size() <= prefix.size()
        || udtCType.compare(0, prefix.size(), prefix) != 0)
        return std::string();
    return udtFieldObjCType(udtCType, Symbol::toLower(memName));
}


// ============================================================
// Fix 085: UDT 对象字段类型推断
// ============================================================
bool CCodeGen::udtFieldIsRawVtableCom(const std::string& udtCType,
                                      const std::string& memberLower) const {
    const std::string prefix = "vb6_type_";
    if (udtCType.size() <= prefix.size() || udtCType.compare(0, prefix.size(), prefix) != 0)
        return false;
    Symbol* udtSym = lookupTypeSymbol(udtCType.substr(prefix.size()));
    if (!udtSym || udtSym->kind != SymbolKind::UserDefinedType) return false;
    const std::string memLower = Symbol::toLower(memberLower);
    for (const auto& mi : udtSym->udtMembers) {
        if (Symbol::toLower(mi.name) != memLower) continue;
        if (mi.typeRefName.empty()) return false;
        const std::string tn = mi.typeRefName;
        std::string shortNm = tn;
        const size_t dotPos = shortNm.find('.');
        if (dotPos != std::string::npos) shortNm = shortNm.substr(dotPos + 1);
        const Symbol* refSym = lookupTypeSymbol(tn);
        if (!refSym) refSym = lookupTypeSymbol(shortNm);
        if (!refSym) refSym = symTab_.lookupModule(tn);
        if (!refSym) refSym = symTab_.lookupModule(shortNm);
        if (!refSym) refSym = symTab_.lookup(shortNm);
        return refSym && (refSym->kind == SymbolKind::ComClass ||
                          refSym->kind == SymbolKind::ComInterface) &&
               isRawVtableSymbol(refSym);
    }
    return false;
}

std::string CCodeGen::udtFieldObjCType(const std::string& udtCType,
                                       const std::string& memberLower) const {
    const std::string prefix = "vb6_type_";
    if (udtCType.size() <= prefix.size() || udtCType.compare(0, prefix.size(), prefix) != 0)
        return "";
    std::string udtName = udtCType.substr(prefix.size());
    Symbol* udtSym = lookupTypeSymbol(udtName);
    if (!udtSym || udtSym->kind != SymbolKind::UserDefinedType) return "";
    std::string memLower = Symbol::toLower(memberLower);
    for (const auto& mi : udtSym->udtMembers) {
        if (Symbol::toLower(mi.name) != memLower) continue;
        if (mi.type == Vb6Type::UserDefinedType) {
            // 嵌套 UDT 字段 (非对象) — 返回其 UDT C 类型供链式推断
            return mi.typeRefName.empty() ? "" : "vb6_type_" + cIdent(mi.typeRefName);
        }
        if (mi.type == Vb6Type::Object) {
            if (!mi.typeRefName.empty()) {
                // VBA. 前缀剥离 (如 VBA.Collection → Collection)
                std::string tn = mi.typeRefName;
                if (tn.size() > 4 && tn.compare(0, 4, "VBA.") == 0) tn = tn.substr(4);
                Symbol* refSym = symTab_.lookupModule(tn);
                if (refSym && refSym->kind == SymbolKind::Class) {
                    // 项目类对象字段 → 类方法/属性调度 (early bound).
                    // 注意: C 层类类型名须用类的规范模块名 (sourceModule), 而非 UDT
                    // 字段中的引用名 (如 tZipFileItem.SourceArchive As "ZipArchive" 实际
                    // 对应 vb6_cls_cZipArchive* — 引用名可能与模块名不同, 用了引用名
                    // 会让 resolveClassMemberCall 查不到成员 (类符号按模块名登记)).
                    // sourceModule 仅在跨模块注入时填写; 类自身符号(当前类模块
                    // 编译中)为空, 此时规范名即当前模块名 moduleName_.
                    std::string clsCanon = !refSym->sourceModule.empty()
                                               ? refSym->sourceModule
                                               : moduleName_;
                    return "vb6_cls_" + cIdent(clsCanon) + "*";
                }
            }
            // Collection/COM/接口 等对象字段 → COM dispatch
            return "void*";
        }
        // ai/022 B08f-1 (D37): 跨模块的 `As <项目类>` 在语义层落到 Variant 兜底 (类名靠
        // semantic_analyzer_decl_type.cpp 那条新增分支存进 typeRefName)。这里按**当前**
        // (stage 3.5 之后，Class 符号已注入)的符号表回判：认得出工程类才当对象字段，
        // 认不出照旧返回 "" —— 现在标量/真 Variant 字段也带名字了，不能顺手误判成对象。
        if (mi.type == Vb6Type::Variant && !mi.typeRefName.empty()) {
            std::string tn = mi.typeRefName;
            if (tn.size() > 4 && tn.compare(0, 4, "VBA.") == 0) tn = tn.substr(4);
            /* b954: 控件类型字段 (PictureCtl As PictureBox 等) 在语义表里落 Variant
               + typeRefName，结构体字段发射成 void*（控件句柄槽），这里必须同口径认成
               对象槽，否则 pData.PictureCtl.Refresh 这类调用不会走晚绑定。 */
            if (controlTypeFromName(tn) != FrmControlType::Unknown) return "void*";
            Symbol* refSym = symTab_.lookupModule(tn);
            if (refSym && refSym->kind == SymbolKind::Class) {
                std::string clsCanon = !refSym->sourceModule.empty()
                                           ? refSym->sourceModule
                                           : moduleName_;
                return "vb6_cls_" + cIdent(clsCanon) + "*";
            }
            // Fix <VBFlexGridDemo>: 与 struct **字段声明侧同源**的一条判据 —— 拿
            // mapTypeRef (定义侧权威, 见 cgen_base_type.cpp:340 ComInterface 分支,
            // 未识别类型 line 478 兜底 return "void*") 会**发**出的那份 C 类型决定
            // marker 归属. 只要字段 C 类型是**指针**, 语义 = 对象槽, 返回 "void*"
            // 让 appendUdtObjFieldMarker 追加 `/* udt objfield void* */` 标记 →
            // 外层 MemberAccessExpr 消费走 vb6_ComCall 晚绑定
            // (cgen_expr_member_generic_access.inc:222 那一支)。
            // CI 现场 (diag212b 的 VTableHandle.h + c3-error.log 双 dump 实证):
            // GA windows-latest runner **没有** SysWOW64\OLEGuids.tlb, 且注册表
            // {5A2B9220-...} 也没登记 (VB4001 warning ×2 直证), 于是 driver
            // 层 typelibRefs 双 miss (loadByClsid + loadByPath) → TLB 里的
            // `IOleInPlaceActiveObject` 从未进符号表 → semantic_analyzer_typeref.cpp:99/116
            // 两处 lookupModule 也 miss → resolveTypeRef 落 line 134 Variant 兜底,
            // typeRefName 存 "OLEGuids.IOleInPlaceActiveObject"。同份字段 mapTypeRef
            // 也 miss → line 478 兜底 → 结构里的字段 C 类型就是 **void***。旧
            // udtFieldObjCType 这条 Variant 分支返回 "" (无 marker) → 外层 MAE
            // fallback (class_fallback.inc:297/300) 发裸 `(*This).OriginalIOleIPAO
            // .QueryInterface(...)` → C2224 ×13 + 级联 C2197/C2198 (VTableHandle.c
            // 459/462/470/476/482/488/510/512/516/524/530/536/542, GA t2 2/2).
            // local 同一份代码走的是**不同**的 TLB 载入结果 (SysWOW64 文件在、
            // 注册表 GUID 在): TLB load → ComInterface 进模块符号表 → pass 1
            // 认得 → mi.type = Object → line 494 分支返回 "void*" → marker 生效
            // → 49ed1b22 那条 lookupTypeSymbol(短名) 兜底本地也不 fire (它已经
            // 从 Object 分支出); 而 CI 上 lookupTypeSymbol 也 miss (TLB 没 load
            // 就没这个符号) —— 所以判据**不能靠符号命中**, 得回到"限定名 (含 '.')
            // 在 VB6 语境里就是 COM 引用库的类型"这条**语法**事实: 无论符号表有
            // 没有, 只要 mapTypeRef 会兜底 "void*", 字段 C 类型就是 void*。
            if (tn.find('.') != std::string::npos) return "void*";
            return "";
        }
        // Fix 177: String 字段 → "BSTR"。调用方 appendUdtObjFieldMarker 只对
        // "void*"/"vb6_cls_*" 追加对象标记, 故新增此返回不影响既有分派;
        // 供 udtFieldIsBstrInCTarget 判定"该字段赋值必须走 vb6_BSTR_Assign 深拷贝"。
        // Fix <vbeclipse> 2026-10-06: 数组成员 (`parts() As String`) 的 mi.type 是
        // String|Array 位组合, 上面的 == 判等天然排除, 其 C 类型是
        // vb6_SafeArray1D* 不是 BSTR, 另走动态数组链路。
        if (mi.type == Vb6Type::String) return "BSTR";
        // 标量/数组等非对象字段
        return "";
    }
    return "";
}


// Fix 177: 从**已生成的 C 目标串**判断"UDT 字段是否为 String"。
// 场景: `VBFlexGridCells.Rows(iRow).Cols(iCol).Text = TextIn` 发射成
//   `VB6_SA_AT(vb6_type_TCELL, VB6_SA_AT(vb6_type_TCOLS, me->..Rows, iRow).Cols, iCol).Text`
// 这类两层 UDT 数组链在 AST 侧解析不出来 (类字段不在 knownUdtVars_, 且
// `Cols() As TCELL` 的成员类型带 Array 标志), 于是 String 字段退化成
// **裸指针赋值** → 存进去的是调用方临时 BSTR 的地址, 返回即悬垂
// (demo 表现: 除前两行外整表读到同一个/垃圾值)。
// 这里改为直接读宏的第一个实参 (元素 UDT 名) + 宏右部的成员名。
bool CCodeGen::udtFieldIsBstrInCTarget(const std::string& target) const {
    // 目标形如 `VB6_SA_AT(vb6_type_TCELL, VB6_SA_AT(vb6_type_TCOLS, me->..Rows,
    // iRow).Cols, iCol).Text`。成员名 = 末尾的 `.Name`; 元素 UDT = **外层**宏的
    // 第一个实参 —— 不能用"第一个逗号", 因为外层实参②自身含嵌套宏的逗号,
    // 必须按括号深度配平后再取逗号。
    size_t dot = target.rfind('.');
    if (dot == std::string::npos || dot + 1 >= target.size()) return false;
    size_t nameEnd = dot + 1;
    while (nameEnd < target.size() &&
           (isalnum((unsigned char)target[nameEnd]) || target[nameEnd] == '_')) ++nameEnd;
    if (nameEnd != target.size() || nameEnd == dot + 1) return false;
    if (target[dot - 1] != ')') return false;
    std::string member = target.substr(dot + 1, nameEnd - dot - 1);

    // 成员所属的宏 = 闭合括号**紧贴** `.` 的那个候选 (即最内层)。逐候选按宏起始
    // 位置推进 (find(macro, cand+1) 会跳过宏名本身从而漏掉嵌套内层); 也不能取
    // "第一个能配平的候选" —— 外层的深度 0 收尾同样合法, 会把元素类型误取成外层
    // 的 TCOLS 而非内层的 TCELL。
    static const std::string macro = "VB6_SA_AT(";
    size_t open = std::string::npos;
    size_t close = std::string::npos;
    for (size_t cand = target.find(macro); cand != std::string::npos && cand < dot;
         cand = target.find(macro, cand + macro.size())) {
        int depth = 1;                       // 宏名自带的 '(' 已被跳过, 未计入
        for (size_t k = cand + macro.size(); k < dot; ++k) {
            if (target[k] == '(') ++depth;
            else if (target[k] == ')' && --depth == 0) {
                if (k + 1 == dot) { open = cand; close = k; }
                break;
            }
        }
    }
    if (open == std::string::npos) return false;
    size_t args = open + macro.size();
    size_t comma = target.find(',', args);
    if (comma == std::string::npos || comma >= close) return false;
    std::string elemCType = target.substr(args, comma - args);
    while (!elemCType.empty() && isspace((unsigned char)elemCType.back())) elemCType.pop_back();
    if (elemCType.rfind("vb6_type_", 0) != 0) return false;
    return udtFieldObjCType(elemCType, Symbol::toLower(member)) == "BSTR";
}


// ---- 账 #118: 定长串 (String * N) 的长度查询 ----
// 见 cgen_helpers.inc 的声明注释。返回非空 = 是定长串, 值即长度表达式。
//
// C30-11 第九十六刀: Len/LenB(<整枚 UDT>) 的声明布局求和。
//
// 真机读数 (.temp/k93/vb6probe/RealMachineProbe.bas):
//   A7  Len({String*5})       = 5    A8  LenB = 10
//   A9  Len({String*5, Long}) = 9    A10 LenB = 16
// 规则: Len = Σ成员 Len（定长串按 N 字符、数值按字节）；
//       LenB = Σ成员 LenB（定长串按 2N）、成员之间按 align（上限 4）对齐、**尾部不补齐**
//       ⇒ {String*5}: 10（不是 12）；{String*5, Long}: 10 →对齐 12 + 4 = 16。
// 认不出的成员在 visit(TypeDecl&) 里就把整枚挡在表外 ⇒ 这里返回 false，调用方退回 sizeof。
bool CCodeGen::udtLayoutSum(const std::string& ctype,
                             int64_t& lenOut, int64_t& lenBOut) const {
    auto it = udtLayout_.find(ctype);
    if (it == udtLayout_.end()) return false;
    int64_t len = 0, off = 0;
    for (const auto& m : it->second) {
        len += m.len;
        if (m.align > 1) off = ((off + m.align - 1) / m.align) * m.align;
        off += m.lenB;
    }
    lenOut = len;
    lenBOut = off;
    return true;
}

std::string CCodeGen::fixedStrLenOfExpr(const ASTNode& expr,
                                        const std::string& altCName) const {
    // ① 裸标识符: 模块级变量 / 局部 / 形参 / 返回值槽
    if (expr.kind == ASTNodeKind::IdentifierExpr) {
        const std::string lower = Symbol::toLower(
            static_cast<const IdentifierExpr&>(expr).name);
        auto it = knownFixedStringLen_.find(lower);
        if (it != knownFixedStringLen_.end()) return it->second;
        if (!altCName.empty()) {
            auto itAlt = knownFixedStringLen_.find(Symbol::toLower(altCName));
            if (itAlt != knownFixedStringLen_.end()) return itAlt->second;
        }
        return "";
    }
    // ② UDT 字段: `r.f` —— 先求对象是哪个 UDT (inferUdtTypeOfExpr 认得裸 UDT 变量、
    //    嵌套 UDT 字段、SA_AT 数组元素等既有形状), 再查该 UDT 的定长字段表。
    //    刻意**不问**字段名跨 UDT 是否唯一: 类型来自对象, 同名不同 UDT 各查各的。
    // b862: udtFixedStrFieldLen_ 在生成每个模块前清空, 声明模块之外查不到。
    // 跨模块 (如 NOTIFYICONDATA 在 modAPI.bas 声明、frmTray.frm 的 With 块里赋
    // .szTip) 回退符号表 UdtMemberInfo::fixedStringLen, 否则目标被当 BSTR 发
    // vb6_BSTR_AssignMove 写进 char[N]。
    auto lookupFixedStrLen = [&](const std::string& udtCType,
                                 const std::string& memberName) -> std::string {
        auto uit = udtFixedStrFieldLen_.find(udtCType);
        if (uit != udtFixedStrFieldLen_.end()) {
            auto mit = uit->second.find(Symbol::toLower(memberName));
            if (mit != uit->second.end() && !mit->second.empty()) return mit->second;
        }
        const Symbol* sym = nullptr;
        if (udtCType.rfind("vb6_type_", 0) == 0 && udtCType.size() > 9) {
            const Symbol* s = symTab_.lookupModule(udtCType.substr(9));
            if (s && s->kind == SymbolKind::UserDefinedType) sym = s;
        }
        if (sym && sym->kind == SymbolKind::UserDefinedType) {
            const std::string lower = Symbol::toLower(memberName);
            for (const auto& mi : sym->udtMembers) {
                if (Symbol::toLower(mi.name) == lower
                    && mi.isFixedString && mi.fixedStringLen > 0) {
                    return std::to_string(mi.fixedStringLen);
                }
            }
        }
        return "";
    };
    if (expr.kind == ASTNodeKind::MemberAccessExpr) {
        auto& ma = static_cast<const MemberAccessExpr&>(expr);
        if (!ma.object) return "";
        const std::string objUdt = inferUdtTypeOfExpr(*ma.object);
        if (objUdt.rfind("vb6_type_", 0) != 0) return "";
        return lookupFixedStrLen(objUdt, ma.memberName);
    }
    // ③ With 块成员: `.f` (WithMemberExpr) —— 对象是 With 临时指针, 其类型由
    //    knownUdtVars_ 按临时名查到 (与 visit(WithMemberExpr&) 的 Unknown 档同一把尺),
    //    再查该 UDT 的定长字段表。
    //    不认这一档的后果 (prjNewAniGif 实测): `With tmpProps: .Version = ReadGifFile(6, True)`
    //    发成 vb6_BSTR_AssignMove(&with->Version, ...) —— 把 BSTR 指针写进 6 字节内联数组,
    //    紧接着的 `LCase(.Version) <> "gif89a"` 又把 char[6] 当 BSTR 读 ⇒ 版本校验永远失败,
    //    GoTo ExitReadRoutine ⇒ gifFrameCount=0 (GIF 不显示)。
    if (expr.kind == ASTNodeKind::WithMemberExpr) {
        if (withObjectVars_.empty()) return "";
        auto& wmFs = static_cast<const WithMemberExpr&>(expr);
        auto vit = knownUdtVars_.find(Symbol::toLower(withObjectVars_.back()));
        if (vit == knownUdtVars_.end()) return "";
        return lookupFixedStrLen(vit->second, wmFs.memberName);
    }
    // ④ §11.232 (第二百五十刀): 定长串**数组元素** `a(1)` / `b(1,2)` —— 基名在
    //    fixedStrArrayElemLen_ 里 (数组声明处登记, 模块级那份跨过程恢复)。
    //    不认这一档的后果 (真机 P362 B10/B11): `a(1) = "abcdefgh"` 原样存 8 个字符、
    //    `a(2) = "ab"` 不补空格 —— 元素被当成普通动态串槽。
    //    只认「基名 + 下标」这一形: 函数调用 `F(1)` 的 callee 也是标识符, 但它不会在
    //    这张表里 (表只由 Dim/Private 的数组声明填), 所以不需要再区分调用/下标。
    if (expr.kind == ASTNodeKind::IndexOrCallExpr) {
        auto& icFs = static_cast<const IndexOrCallExpr&>(expr);
        if (icFs.callee && icFs.callee->kind == ASTNodeKind::IdentifierExpr) {
            const std::string baseFs = Symbol::toLower(
                static_cast<const IdentifierExpr&>(*icFs.callee).name);
            auto itFs = fixedStrArrayElemLen_.find(baseFs);
            if (itFs != fixedStrArrayElemLen_.end()) return itFs->second;
        }
        return "";
    }
    return "";
}


std::string CCodeGen::appendUdtObjFieldMarker(const std::string& objExpr,
                                              const std::string& udtCType,
                                              const std::string& member,
                                              const std::string& accessOp) const {
    std::string fieldCType = udtFieldObjCType(udtCType, Symbol::toLower(member));
    std::string fieldAccess = objExpr + accessOp
        + cIdent(canonicalUdtMemberName(udtCType, member));
    // 仅对象字段 (项目类 vb6_cls_* / Collection·COM void*) 才追加标记;
    // 嵌套 UDT (vb6_type_*) 与标量/字符串等原样返回 — 嵌套 UDT 继续由
    // inferUdtTypeOfExpr / 普通字段拼接处理, 标记残留会干扰函数参数等上下文.
    if (fieldCType != "void*" && fieldCType.rfind("vb6_cls_", 0) != 0) return fieldAccess;
    return fieldAccess + "  /* udt objfield " + fieldCType + " */";
}



// Fix 084o: 需要 int32_t 上下文中的 Variant 表达式 → vb6_VariantToLong 包装
//
// 账 #305 §11.139 (第一百五十七刀): “读口已经交回标量”的那三档只在这里定义一次。
bool CCodeGen::isScalarComReadText(const std::string& cExpr) {
    return cExpr.compare(0, 18, "vb6_ComGetIntProp(") == 0
        || cExpr.compare(0, 21, "vb6_ComGetDoubleProp(") == 0
        || cExpr.compare(0, 23, "vb6_ComGetLongPtrProp(") == 0;
}

std::string CCodeGen::toLongIfVariant(const std::string& cExpr, const Expr* astExpr) {
    // 账 #305 §11.139 (第一百五十七刀): **读口已经交回标量** 时不再套 VariantToLong。
    //
    // 撞见的形态 (`.temp/k158/p1`, 工程类 `Property Get V() As Variant`):
    //     n = o.V   →   vb6_ChkLong(vb6_VariantToLong(vb6_ComGetIntProp(o, L"V")))
    //     → **C2440**: int32_t 转不成 vb6_VARIANT（整份工程编不过）。
    // 两站各说一套: 读口按目标档发出的是 `int32_t` 那一发（它内部已经做过
    // VariantChangeType + VarClear），而这一问按 AST 的**声明档**（Variant）
    // 又套了一层拆箱 —— 那一层要的入参是 vb6_VARIANT。
    // 判据只看**已经发出来的那一段文本**（与 §11.137 同一条纪律：信发生过的事，
    // 不信对它的描述），因此对今天能编译的表达式零影响：能走到这里的
    // `vb6_ComGetIntProp(` 以前一律是 C2440。
    if (isScalarComReadText(cExpr)) return cExpr;
    // 无类型 COM 属性读 (vb6_ComGetProp) 的静态 C 类型是 void* (指向 VARIANT)，
    // 参与算术/整除前必须先按 VB6 语义取值 (与 unwrapBareComCall108 同口径)。
    if (cExpr.compare(0, 15, "vb6_ComGetProp(") == 0)
        return "vb6_VariantToLong(vb6_VariantFromComResult(" + cExpr + "))";
    // 账 §56.40: 这一问原本传 nullptr (ast 不可得), 只剩**文本那一半** ——
    // 于是「UDT 字段声明为 Variant」「项目/类函数返回 Variant」这一族 (C 文本是
    // VB6_SA_AT(vb6_type_X, arr, i).member / vb6_<Cls>_<Fn>(...), 不命中任何
    // 前缀表) 一律不拆箱 ⇒ 整只 vb6_VARIANT 交给 int32_t 形参 ⇒ C2440
    // (PhotoDemon Evaluator.c 494/514: (int32_t)(vb6_Evaluator_Eval(l))、
    // vb6_Pow(vb6_Evaluator_Eval(l), …))。astExpr 是现成的形参, 问上它 ——
    // isDefinitelyVariantExpr 本来就答得对 (AST 那一半是权威)。
    if (isVariantSlot(cExpr, astExpr)) return "vb6_VariantToLong(" + cExpr + ")";
    if (astExpr && astExpr->kind == ASTNodeKind::IdentifierExpr) {
        auto& ident = static_cast<IdentifierExpr&>(const_cast<Expr&>(*astExpr));
        std::string lower = ident.name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        if (knownVariantVars_.count(lower)) return "vb6_VariantToLong(" + cExpr + ")";
    }
    return cExpr;
}

// Fix 156: 需要 double 上下文中的 Variant 表达式 → vb6_VariantToDouble 包装.
// VB6 浮点除法 `/` 生成 `((double)(L) / (double)(R))`; 当 L/R 是 vb6_VARIANT
// 结构体时 C 强制转换非法 → C2440 "函数/类型强制转换表达式: 无法从
// “vb6_VARIANT”转换为“double”".
//   VBFlexGrid.ctl Property Let FloatFromVariant 系: Select Case VarType(Value)
//     Case vbDouble: Int64 = Value / 10000   (Value 是 ByVal Variant)
//     → 原生成 Int64 = ((double)(Value) / (double)(10000.0)); C2440.
// 与 toLongIfVariant 同构 (整除 \ 已在 Fix 084o 用同款处理), 仅提取函数换成
// vb6_VariantToDouble. 未判为 Variant 时原样返回, 故对今天能编译的表达式零影响.
std::string CCodeGen::toDoubleIfVariant(const std::string& cExpr, const Expr* astExpr) {
    // 同上 (Fix 156 的配套): 无类型 COM 属性读参与浮点除法时先解包成数值。
    if (cExpr.compare(0, 15, "vb6_ComGetProp(") == 0)
        return "vb6_VariantToDouble(vb6_VariantFromComResult(" + cExpr + "))";
    // 账 §56.59（C2440 桶 A 续）: 无类型 COM **方法**调用（vb6_ComCall 返回堆
    // VARIANT 的 void*）参与浮点运算时同样解包。PhotoDemon pdLayerList.c 334:
    // `lbView.GetListItemHeight / 2` 旧发 `(double)(vb6_ComCall(...))` ⇒ void*→double。
    if (cExpr.compare(0, 12, "vb6_ComCall(") == 0)
        return "vb6_VariantToDouble(vb6_VariantFromComResult(" + cExpr + "))";
    // 账 §56.40: 与上面 toLongIfVariant 同一刀 —— 问上 AST 那一半 (astExpr 是
    // 现成形参), 不再只剩文本投影 ⇒ 「UDT 字段声明为 Variant」「函数返回
    // Variant」这一族在浮点上下文里也拆箱 (PhotoDemon Evaluator.c 514:
    // vb6_Pow(vb6_Evaluator_Eval(l), …) —— 两个形参都是 double)。
    if (isVariantSlot(cExpr, astExpr)) return "vb6_VariantToDouble(" + cExpr + ")";
    if (astExpr && astExpr->kind == ASTNodeKind::IdentifierExpr) {
        auto& ident = static_cast<IdentifierExpr&>(const_cast<Expr&>(*astExpr));
        std::string lower = ident.name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        if (knownVariantVars_.count(lower)) return "vb6_VariantToDouble(" + cExpr + ")";
    }
    return cExpr;
}

// 账 §56.40: toLongIfVariant 的**字符串**版 (第三枚)。与前两枚同构 —— 只把提取
// 函数换成 vb6_VariantToString (BSTR 交出的是新分配的那一份, 与 RTL 的
// vb6_BSTR_AssignMove 配对)。
// 消费点: Like 运算符的两个操作数 (vb6_Like(BSTR, BSTR))。此前那一路把操作数
// **原样**递进去 ⇒ 整只 vb6_VARIANT 结构体交给 BSTR 形参 ⇒ C2440
// (PhotoDemon Evaluator.c 474: vb6_Like(vb6_Evaluator_Eval(l), vb6_Evaluator_Eval(r)))。
std::string CCodeGen::toStringIfVariant(const std::string& cExpr, const Expr* astExpr) {
    // 第六十二刀: `Like` 这一站**不纳入严格口径**。VB6 的 `Null Like "a"` 结果是 Null
    // （不是 94），而本刀所有读数都没量过 Like；没读数的格子不许顺手收紧，
    // 否则就是拿一个错换另一个错。故这里保持原宽松出口。
    if (cExpr.compare(0, 15, "vb6_ComGetProp(") == 0)
        return "vb6_VariantToString(vb6_VariantFromComResult(" + cExpr + "))";
    if (isVariantSlot(cExpr, astExpr)) return "vb6_VariantToString(" + cExpr + ")";
    if (astExpr && astExpr->kind == ASTNodeKind::IdentifierExpr) {
        auto& ident = static_cast<IdentifierExpr&>(const_cast<Expr&>(*astExpr));
        std::string lower = ident.name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        if (knownVariantVars_.count(lower)) return "vb6_VariantToString(" + cExpr + ")";
    }
    return cExpr;
}
// ============================================================
// Fix 178: 含所有权成员 (String / 动态数组 / Variant / 嵌套 UDT) 的 UDT 深拷贝
// ============================================================
// VB6 运行时按类型描述符复制 UDT: `b = a` 与 `LSet b = a` 之后 b 拥有**自己的一份**
// String/子数组/Variant。C 端 `b = a` (以及 LSet 落的 memcpy) 是浅拷贝, 成员指针被
// 两个变量共享 → 一处写、多处变。VBFlexGridDemo 的 PropRows Let 用
//   LSet VBFlexGridCells.Rows(i) = VBFlexGridDefaultCols
// 填新行, 于是行 2..149 的 Cols 载体全部别名到行 0 (探针: 写 (9,15)="NINE" 后
// 读 0/2/9/11 行四格同值)。这里按符号表的成员元数据为每个此类 UDT 生成一个 static
// 拷贝函数: 标量直赋、String 复制、动态数组走 vb6_ArrayAssign1D_Cb、嵌套 UDT 递归。
// 对象/接口成员维持按位 (与既有代码同口径, 不引入 AddRef/Release 失衡)。

namespace {

// "vb6_type_TCELL" → "TCELL"; 非 UDT C 类型串返回空
std::string udtNameOfCType(const std::string& udtCType) {
    const std::string prefix = "vb6_type_";
    if (udtCType.size() <= prefix.size() || udtCType.compare(0, prefix.size(), prefix) != 0)
        return "";
    return udtCType.substr(prefix.size());
}

// 剥掉 Array/ByRef 位标志, 取基础类型
Vb6Type udtBaseType(Vb6Type t) {
    uint16_t v = static_cast<uint16_t>(t);
    v &= ~static_cast<uint16_t>(Vb6Type::Array);
    v &= ~static_cast<uint16_t>(Vb6Type::ByRef);
    return static_cast<Vb6Type>(v);
}

} // namespace

// 符号表里的 UDT 符号 (vb6_type_X ← X); 查不到返回 nullptr
static const Symbol* udtSymbolOf(const SymbolTable& symTab, const std::string& udtCType) {
    std::string name = udtNameOfCType(udtCType);
    if (name.empty()) return nullptr;
    const Symbol* s = symTab.lookupModule(name);
    if (s && s->kind == SymbolKind::UserDefinedType) return s;
    return nullptr;
}

bool CCodeGen::udtHasOwnedMembersR(const std::string& udtCType,
                                   std::vector<std::string>& stack) const {
    const Symbol* sym = udtSymbolOf(symTab_, udtCType);
    if (!sym) return false;                     // 无元数据 → 不敢当所有权处理
    for (const auto& s : stack) if (s == udtCType) return false;  // 自引用防御
    stack.push_back(udtCType);
    bool owned = false;
    for (const auto& mi : sym->udtMembers) {
        Vb6Type bt = udtBaseType(mi.type);
        // 定长字符串成员是内联 char[N]: 没有所有权, 不当 String 处理。
        // 跨模块时这条信息只能从符号表来 (udtFixedStrFieldLen_ 在声明模块之外为空)。
        if (mi.isFixedString) continue;
        // 定长数组成员与动态数组成员: 载体本身/元素可能持所有权
        if (mi.isArrayDynamic) { owned = true; break; }
        if (bt == Vb6Type::String || bt == Vb6Type::Variant) { owned = true; break; }
        if (bt == Vb6Type::UserDefinedType && !mi.typeRefName.empty()) {
            if (udtHasOwnedMembersR("vb6_type_" + cIdent(mi.typeRefName), stack)) {
                owned = true; break;
            }
        }
    }
    stack.pop_back();
    return owned;
}

bool CCodeGen::udtHasOwnedMembers(const std::string& udtCType) const {
    std::vector<std::string> stack;
    return udtHasOwnedMembersR(udtCType, stack);
}

void CCodeGen::requestUdtCopy(const std::string& udtCType, bool needVoidPtrWrapper) const {
    if (udtNameOfCType(udtCType).empty()) return;
    auto it = udtCopyRequested_.find(udtCType);
    if (it == udtCopyRequested_.end()) {
        udtCopyRequested_[udtCType] = needVoidPtrWrapper;
    } else if (needVoidPtrWrapper) {
        it->second = true;   // 只能升级: 有一处当数组元素用就需要 void* 版
    }
}

std::string CCodeGen::udtDeepCopyAssign(const Expr& targetNode, const std::string& target,
                                        const Expr* valueNode,
                                        const std::string& value) const {
    if (value.empty() || target.empty()) return "";
    // 整体数组引用 (`A()` / `.Cols()`) 不是 UDT 结构体而是载体指针: 那里
    // inferUdtTypeOfExpr 给出的是**元素** UDT 类型, 按结构体深拷贝会把指针当结构体拷。
    // 该形态由 Fix 170/178 的 wrapWholeArrayAssign (vb6_ArrayAssign1D_Cb) 负责。
    if (isWholeArrayRef(&targetNode) || isWholeArrayRef(valueNode)) return "";
    // 目标 UDT: 优先从已生成的 C 串解析 (下标宏最具体), 退回 AST 推断
    std::string tgtUdt;
    if (target.compare(0, 7, "VB6_SA_") == 0) {
        size_t vp = target.find("vb6_type_");
        if (vp != std::string::npos) {
            size_t end = target.find_first_of(",)", vp);
            if (end != std::string::npos) tgtUdt = target.substr(vp, end - vp);
        }
    }
    if (tgtUdt.empty()) tgtUdt = inferUdtTypeOfExpr(targetNode);
    if (udtNameOfCType(tgtUdt).empty()) return "";
    if (!valueNode) return "";
    std::string valUdt = inferUdtTypeOfExpr(*valueNode);
    if (valUdt != tgtUdt) return "";             // 异型 UDT / 非 UDT → 维持原路径
    if (!udtHasOwnedMembers(tgtUdt)) return "";
    requestUdtCopy(tgtUdt, false);
    // RHS 是**函数调用** (UDT 返回值): `&fn(...)` 不是左值 → C2102。
    // VB6 里 `Seg(0) = MakeBytes(ba)` 合法, C 侧要落一格临时再取址。
    // 数组元素/成员访问 (`VB6_SA_AT(...)`、`x->y`) 是可取址的左值, 不走这一支。
    bool rhsIsCall = (valueNode->kind == ASTNodeKind::IndexOrCallExpr
                      && value.find("VB6_SA_") != 0 && value.back() == ')');
    if (rhsIsCall) {
        static int udtTmpSeq = 0;
        std::string tmp = "_vb6_udt_tmp" + std::to_string(++udtTmpSeq);
        return "{ " + tgtUdt + " " + tmp + " = " + value + "; vb6_udtcpy_"
               + udtNameOfCType(tgtUdt) + "(&" + target + ", &" + tmp
               + "); }  /* Fix 178+UDT 返回临时 */";
    }
    return "vb6_udtcpy_" + udtNameOfCType(tgtUdt) + "(&" + target + ", &" + value
           + ");  /* Fix 178: UDT 深拷贝 */";
}

// 本模块请求到的全部 UDT 拷贝函数 (含依赖闭包)。先给前向声明再给定义, 因此集合内
// 的相互引用与输出顺序无关。
std::string CCodeGen::emitUdtCopyBlock() const {
    if (udtCopyRequested_.empty()) return "";

    // udtCType → 是否需要 void* 薄封装 (作为 vb6_udt_elem_copy 传入)
    std::map<std::string, bool> need;
    std::vector<std::string> work;
    std::set<std::string> queued;
    for (const auto& kv : udtCopyRequested_) {
        need[kv.first] = kv.second;
        work.push_back(kv.first);
        queued.insert(kv.first);
    }
    while (!work.empty()) {
        std::string udtCType = work.back();
        work.pop_back();
        const Symbol* sym = udtSymbolOf(symTab_, udtCType);
        if (!sym) continue;
        for (const auto& mi : sym->udtMembers) {
            if (udtBaseType(mi.type) != Vb6Type::UserDefinedType || mi.typeRefName.empty())
                continue;
            std::string sub = "vb6_type_" + cIdent(mi.typeRefName);
            if (udtNameOfCType(sub).empty() || !udtHasOwnedMembers(sub)) continue;
            bool asElemCb = mi.isArrayDynamic;   // 动态数组元素 → 回调要 void* 版
            auto it = need.find(sub);
            if (it == need.end()) need[sub] = asElemCb;
            else if (asElemCb) it->second = true;
            if (queued.insert(sub).second) work.push_back(sub);
        }
    }

    std::string out;
    out += "\n/* === Fix 178: 含所有权成员的 UDT 深拷贝 (自动生成) === */\n";
    for (const auto& kv : need) {
        std::string n = udtNameOfCType(kv.first);
        out += "static void vb6_udtcpy_" + n + "(vb6_type_" + n + "* d, const vb6_type_"
             + n + "* s);\n";
        if (kv.second)
            out += "static void vb6_udtcpy_" + n + "_v(void* d, const void* s);\n";
    }
    out += "\n";

    for (const auto& kv : need) {
        const std::string& udtCType = kv.first;
        std::string n = udtNameOfCType(udtCType);
        const Symbol* sym = udtSymbolOf(symTab_, udtCType);
        out += "static void vb6_udtcpy_" + n + "(vb6_type_" + n + "* d, const vb6_type_"
             + n + "* s) {\n";
        out += "    if (d == s) return;\n";
        if (!sym) {                       // 元数据缺失: 退化成按位 (不会误释放)
            out += "    *d = *s;\n}\n\n";
            if (kv.second)
                out += "static void vb6_udtcpy_" + n + "_v(void* d, const void* s) {\n"
                       "    vb6_udtcpy_" + n + "((vb6_type_" + n + "*)d, (const vb6_type_"
                     + n + "*)s);\n}\n\n";
            continue;
        }
        for (const auto& mi : sym->udtMembers) {
            std::string fn = cIdent(mi.name);
            if (fn.empty()) continue;
            std::string dl = "d->" + fn, sl = "s->" + fn;
            Vb6Type bt = udtBaseType(mi.type);
            std::string subUdt = (bt == Vb6Type::UserDefinedType && !mi.typeRefName.empty())
                                     ? ("vb6_type_" + cIdent(mi.typeRefName)) : "";
            bool subOwned = !subUdt.empty() && udtHasOwnedMembers(subUdt);
            bool scalarOwned = (bt == Vb6Type::String || bt == Vb6Type::Variant);

            // 定长串字段的 C ABI 是内联 char[N] —— 跨模块 UDT 也要按字节拷。
            // 旧形状只看 udtFixedStrFieldLen_ (仅声明模块有), 使用方模块落回
            // BSTR 深拷贝 ⇒ `d->VendorId = SysAllocString(...)` 触发 C2106。
            if (mi.isFixedString) {
                out += "    memcpy(" + dl + ", " + sl + ", sizeof(" + dl + "));\n";
                continue;
            }

            if (mi.arraySize > 0) {
                // 定长数组成员: 发射形态是 `T Name[...]` (账 #262 起多维也是 —— `T Name[r][c]`)，
                // 不能整体赋值。
                if (!scalarOwned && !subOwned) {
                    out += "    memcpy(" + dl + ", " + sl + ", sizeof(" + dl + "));\n";
                    continue;
                }
                // 账 #262/#265: 逐格走**扁平元素指针**，秩有几维都只数一遍格子。
                // 旧写法是 `sizeof(d->S) / sizeof(d->S[_i])` —— 两个毛病: ① `_i` 写在
                // 它自己那条声明**之前** ⇒ C2065 (实物: 任何带定长 String/Variant 数组成员
                // 且会被赋值的 UDT 都编不过，语料里 0 处所以从没响过)；② 多维成员那样数出来
                // 的是**行数**，会把 4 格当 2 格拷。`sizeof(*_dp)` 由 C 按元素类型算，与秩无关。
                std::string elemC = (bt == Vb6Type::String) ? "BSTR"
                              : (bt == Vb6Type::Variant) ? "vb6_VARIANT" : subUdt;
                if (elemC.empty()) continue;   // 认不出元素档就不动这一格 (按位拷已过)
                out += "    { " + elemC + "* _dp = (" + elemC + "*)&d->" + fn
                     + "; const " + elemC + "* _sp = (const " + elemC + "*)&s->" + fn + ";\n";
                out += "      int32_t _i; int32_t _n = (int32_t)(sizeof(d->" + fn
                     + ") / sizeof(*_dp));\n";
                out += "      for (_i = 0; _i < _n; _i++) {\n";
                if (bt == Vb6Type::String) {
                    out += "        BSTR _o = _dp[_i]; _dp[_i] = _sp[_i] ? SysAllocString(_sp[_i]) : NULL;\n"
                           "        if (_o && _o != _sp[_i]) vb6_BSTR_Free(_o);\n";
                } else if (bt == Vb6Type::Variant) {
                    out += "        vb6_VariantClear(&_dp[_i]); vb6_VariantCopy(&_dp[_i], &_sp[_i]);\n";
                } else {
                    out += "        vb6_udtcpy_" + udtNameOfCType(subUdt) + "(&_dp[_i], &_sp[_i]);\n";
                }
                out += "      }\n    }\n";
                continue;
            }
            if (mi.isArrayDynamic) {
                // 动态数组成员: 载体必须各持一份; 元素含所有权时交给回调逐个深拷贝
                std::string cb = "NULL";
                if (subOwned) cb = "vb6_udtcpy_" + udtNameOfCType(subUdt) + "_v";
                out += "    { vb6_SafeArray1D* _o = d->" + fn + ";\n"
                       "      d->" + fn + " = vb6_ArrayAssign1D_Cb(NULL, s->" + fn + ", "
                     + cb + ");\n"
                       "      if (_o && _o != s->" + fn + ") vb6_SafeArrayDestroy1D(_o);\n"
                       "    }\n";
                continue;
            }
            {
                // 账 (prjNewAniGif ucGIF): UDT 定长串字段 (`Type T: Version As String * 6`)
                // 的 C ABI 是内联 `char[6]`, **不是** BSTR。平米深拷会发
                // `d->Version = SysAllocString(s->Version)` ⇒ C2106 (char[6] 不可赋值)。
                // 定长串没有所有权, 拷字节就是全部语义 (源侧已按 N 右补空格)。
                auto fsIt = udtFixedStrFieldLen_.find(udtCType);
                if (fsIt != udtFixedStrFieldLen_.end()) {
                    auto fIt = fsIt->second.find(Symbol::toLower(mi.name));
                    if (fIt != fsIt->second.end() && !fIt->second.empty()) {
                        out += "    memcpy(d->" + fn + ", s->" + fn + ", " + fIt->second + ");\n";
                        continue;
                    }
                }
            }
            if (bt == Vb6Type::String) {
                out += "    { BSTR _o = d->" + fn + "; d->" + fn
                     + " = s->" + fn + " ? SysAllocString(s->" + fn + ") : NULL;\n"
                       "      if (_o && _o != s->" + fn + ") vb6_BSTR_Free(_o);\n    }\n";
                continue;
            }
            if (bt == Vb6Type::Variant) {
                out += "    vb6_VariantClear(&" + dl + "); vb6_VariantCopy(&" + dl + ", &"
                     + sl + ");\n";
                continue;
            }
            if (subOwned) {
                out += "    vb6_udtcpy_" + udtNameOfCType(subUdt) + "(&" + dl + ", &" + sl
                     + ");\n";
                continue;
            }
            out += "    " + dl + " = " + sl + ";\n";   // 标量/对象指针: 按位
        }
        out += "}\n";
        if (kv.second)
            out += "static void vb6_udtcpy_" + n + "_v(void* d, const void* s) {\n"
                   "    vb6_udtcpy_" + n + "((vb6_type_" + n + "*)d, (const vb6_type_"
                 + n + "*)s);\n}\n";
        out += "\n";
    }
    return out;
}

} // namespace vb6c3
