#include "backend/cgen.hpp"
#include "common/canvas_drawing.hpp"  // 账 #232①: 画布动词表 (Printer 成员那一路问它要名字)
#include "common/host_pseudo.hpp"     // Fix 255: precheck 里限定形式的宿主集合 (PropertyPage.Controls.X) 问那张表
#include "common/vba_math.hpp"        // VBA.Math 成员名单的唯一出口 (语义层同一张表)
#include "common/vbrun_enums.hpp"     // VBRUN 类型库枚举 (msvbvm60.dll TYPELIB 资源 #3): VBRUN.<Enum>.<Member>
#include "common/vba_enums.hpp"       // VBA 类型库枚举 (msvbvm60.dll TYPELIB 资源 #1): VBA.<Enum>.<Member>
#include "common/int_literal.hpp"     // b987: intConstLiteral (INT32_MIN 安全字面量)
#include "common/vb_global_members.hpp" // b990: VBGlobal member list (vb6.olb "VB" library)
#include <algorithm>
#include <cctype>
#include <iostream>
#include <cstdlib>
#include <functional>
#include <cstdio>
#include <unordered_set>
#include "driver/detail/phase_timing.hpp"   // ai/030 续: member 分段打点 (c3StatSplit; 必须在 namespace 外)

namespace vb6c3 {

// ucTreeView: `VBA.Left$(Path, 1)` (Node.cls) 出现在**调用位置**时, 符号表里没有
// 名为 "Left" 的 Symbol, precheck 的 VBA 分支落空 → M22 模块限定回退发出
// `vb6_VBA_Left_` ($ 被 cIdent 变成 _) ⇒ LNK2019。内置表只被裸 `Left$` 那一路用到,
// 这里搬进来给 VBA 分支做兜底 (内部链接, 各 TU 各持一份副本)。
#include "backend/detail/expr/cgen_expr_ident_builtin_table.inc"

// --- cgen_expr_member.cpp: MemberAccessExpr 求值（类成员 / COM / UDT 字段访问） ---
// 2026-09-17 拆分：原 1496 行单文件（CCodeGen::visit(MemberAccessExpr&) 函数体 1481 行）拆为
//   本文件（伞文件）                          —— include + namespace + 函数签名
//   detail/cgen_expr_member_precheck.inc      —— AddressOf 模块限定函数 / Err·内建对象 / 控件数组 / 内置对象方法（原 13~131 行）
//   detail/cgen_expr_member_form_builtin.inc  —— Form 的 Me.member（Fix 023e）与 IdentifierExpr 首段：App / 窗体默认实例 / Clipboard·Screen·Printer·Forms / 控件属性（原 132~362 行）
//   detail/cgen_expr_member_obj_dispatch.inc  —— COM 前期绑定·接口·后期绑定·Variant·promoted 分派；UDT 字段与函数名引用（Fix 031/085/084z-4/086）（原 363~552 行）
//   detail/cgen_expr_member_class_module.inc  —— 类实例成员分派（优先级2）与模块名.方法（优先级3）、模块前缀解析（原 553~774 行）
//   detail/cgen_expr_member_m22_module.inc    —— M22 跨模块变量访问与函数调用结果上的方法调用（Fix 083d/084y-4）（原 775~943 行）
//   detail/cgen_expr_member_generic_access.inc—— 通用成员访问 + 链式 COM 检测 / Variant 数组元素 / UDT 字段链（Fix 090af/085）（原 944~1063 行）
//   detail/cgen_expr_member_voidptr_com.inc   —— void* 字段的 COM 化（Fix 023）与类方法链式调用（Fix 015）（原 1064~1254 行）
//   detail/cgen_expr_member_class_fallback.inc—— 类实例成员 fallback（Fix 010r-10/011r-1/014）与函数尾（原 1255~1493 行）
// 八个 .inc 是「函数体片段」，在 visit(MemberAccessExpr&) 函数体内被 #include（C++ 允许），故不用 .cpp/.hpp 后缀 ——
// 它们不是独立编译单元，单独 include 会编译不过。片段内容逐行未改（含原缩进层级）→ 零行为改动。

// b990: VB6 runtime library "VB" (vb6.olb, "Visual Basic objects and procedures").
// Its VBGlobal interface exposes the same globals as the bare names (App / Screen /
// Clipboard / Printer / Printers / Forms / LoadPicture / SavePicture / LoadRes* /
// Licenses / Load / Unload). `VB.<member>` is lowered to the bare identifier so the
// existing bare-name codegen paths apply verbatim (and handles stay pointer-width
// instead of VB6's 32-bit Long). Member list: common/vb_global_members.hpp.
void CCodeGen::visit(MemberAccessExpr& node) {
    // b990: VB library qualifier lowering. `VB.Global` is the runtime Global coclass
    // singleton (RTL vb6_VB_Global); the other VBGlobal members are bare globals.
    if (node.object && node.object->kind == ASTNodeKind::IdentifierExpr) {
        auto& vbId = static_cast<IdentifierExpr&>(*node.object);
        const std::string vbLow = Symbol::toLower(vbId.name);
        if (vbGlobalQualifierLower(vbLow) && !knownLocalVars_.count(vbLow)
            && !knownVariantVars_.count(vbLow) && !knownObjectVars_.count(vbLow)) {
            const std::string vbMem = Symbol::toLower(node.memberName);
            if (vbMem == "global") {
                lastExpr_ = "vb6_VB_Global";
                return;
            }
            if (vbGlobalMemberLower(vbMem)) {
                IdentifierExpr bareVb(node.loc, node.memberName);
                emitExpr(bareVb);
                return;
            }
        }
    }
    // b990: `VB.Global.<member>` — the Global coclass singleton also exposes the
    // VBGlobal members directly (VB.Global.Load / VB.Global.App.Path / VB.Global.Licenses.Add).
    // Collapse the `VB.Global.` prefix exactly like `VB.` above.
    if (node.object && node.object->kind == ASTNodeKind::MemberAccessExpr) {
        auto& gWrap = static_cast<MemberAccessExpr&>(*node.object);
        if (gWrap.object && gWrap.object->kind == ASTNodeKind::IdentifierExpr) {
            auto& gRoot = static_cast<IdentifierExpr&>(*gWrap.object);
            const std::string gRootLow = Symbol::toLower(gRoot.name);
            if (vbGlobalQualifierLower(gRootLow) && !knownLocalVars_.count(gRootLow)
                && !knownVariantVars_.count(gRootLow) && !knownObjectVars_.count(gRootLow)
                && Symbol::toLower(gWrap.memberName) == "global"
                && vbGlobalMemberLower(Symbol::toLower(node.memberName))) {
                IdentifierExpr bareGlob(node.loc, node.memberName);
                emitExpr(bareGlob);
                return;
            }
        }
    }
    // Chain form `VB.<member>.<rest>` (VB.App.Path / VB.Printer.Print / VB.Forms.Count):
    // rewrite the object to the bare identifier so the existing bare-name member
    // handlers (App/Screen/Clipboard/Printer/Forms/Printers branches) apply.
    if (node.object && node.object->kind == ASTNodeKind::MemberAccessExpr) {
        auto& midVb = static_cast<MemberAccessExpr&>(*node.object);
        if (midVb.object && midVb.object->kind == ASTNodeKind::IdentifierExpr) {
            auto& rootVb = static_cast<IdentifierExpr&>(*midVb.object);
            const std::string rootVbLow = Symbol::toLower(rootVb.name);
            if (vbGlobalQualifierLower(rootVbLow)
                && !knownLocalVars_.count(rootVbLow)
                && !knownVariantVars_.count(rootVbLow)
                && !knownObjectVars_.count(rootVbLow)
                && vbGlobalMemberLower(Symbol::toLower(midVb.memberName))) {
                node.object = std::make_unique<IdentifierExpr>(midVb.loc, midVb.memberName);
            }
        } else if (midVb.object && midVb.object->kind == ASTNodeKind::MemberAccessExpr
                   && vbGlobalMemberLower(Symbol::toLower(midVb.memberName))) {
            // `VB.Global.<member>.<rest>`: midVb is `VB.Global.<member>`.
            auto& gWrap2 = static_cast<MemberAccessExpr&>(*midVb.object);
            if (gWrap2.object && gWrap2.object->kind == ASTNodeKind::IdentifierExpr) {
                auto& gRoot2 = static_cast<IdentifierExpr&>(*gWrap2.object);
                const std::string gRoot2Low = Symbol::toLower(gRoot2.name);
                if (vbGlobalQualifierLower(gRoot2Low) && !knownLocalVars_.count(gRoot2Low)
                    && !knownVariantVars_.count(gRoot2Low) && !knownObjectVars_.count(gRoot2Low)
                    && Symbol::toLower(gWrap2.memberName) == "global") {
                    node.object = std::make_unique<IdentifierExpr>(midVb.loc, midVb.memberName);
                }
            }
        }
    }
    // VBRUN type library qualified enum constant: VBRUN.<EnumName>.<MemberName>.
    // The enum metadata lives in common/vbrun_enums.hpp (same table that registers the
    // builtin EnumType symbols); fold the member to its numeric value here. Two-segment
    // `Enum.Member` is handled by the generic EnumType path in m22_module.inc.
    if (!asCallCallee_ && node.object && node.object->kind == ASTNodeKind::MemberAccessExpr) {
        auto& midVb = static_cast<MemberAccessExpr&>(*node.object);
        if (midVb.object && midVb.object->kind == ASTNodeKind::IdentifierExpr) {
            const std::string rootVb = Symbol::toLower(
                static_cast<IdentifierExpr&>(*midVb.object).name);
            if (rootVb == "vbrun" && !knownLocalVars_.count(rootVb)) {
                long long enumValVb = 0;
                if (vbrunEnumMemberValue(midVb.memberName, node.memberName, enumValVb)) {
                    lastExpr_ = intConstLiteral(enumValVb);
                    return;
                }
            }
            // b988: VBA type library three-segment enum constant: VBA.<Enum>.<Member>
            // (and VBA5 alias). Metadata in common/vba_enums.hpp (14 enums / 117 members).
            if ((rootVb == "vba" || rootVb == "vba5") && !knownLocalVars_.count(rootVb)) {
                long long enumValVba = 0;
                if (vbaEnumMemberValue(midVb.memberName, node.memberName, enumValVba)) {
                    lastExpr_ = intConstLiteral(enumValVba);
                    return;
                }
            }
        }
    }
    // 账 #b850 (KafraDesk 簇 A1 续): typelib 三段限定枚举/常量 `Lib.EnumType.Member`。
    //   b848 的 m22 闸只折两段 `Lib.Member`; 三段如 `WinSubHook.eWindowClass.AS_WINDOWCLASS`
    //   的中间层 `WinSubHook.eWindowClass` 命中 EnumType(非 const) → 发成未声明
    //   `vb6_WinSubHook_eWindowClass` 再 `.AS_WINDOWCLASS` → C2224。
    //   这里在链顶一刀截住: **仅当 node.object 本身是成员访问(3+段)** 且 链根标识符∈已知
    //   typelib 库名集合 且 叶成员按裸符号查是带 const 值的 EnumMember/Constant → 整链内联该值
    //   (枚举成员由 driver 按裸名登记, 见 b818)。窄门控: 集合空/非链/叶非 const 一律不碰
    //   → 2 段仍走 b848、既有链式 (obj.Method / VBMAN.HttpClient.Fetch 叶是函数) 逐字不变。
    if (!knownTypelibLibNames_.empty() && !asCallCallee_
        && node.object && node.object->kind == ASTNodeKind::MemberAccessExpr) {
        const ASTNode* root850 = &node;
        while (root850 && root850->kind == ASTNodeKind::MemberAccessExpr) {
            root850 = static_cast<const MemberAccessExpr&>(*root850).object.get();
        }
        if (root850 && root850->kind == ASTNodeKind::IdentifierExpr) {
            std::string rootLower850 = Symbol::toLower(
                static_cast<const IdentifierExpr&>(*root850).name);
            if (knownTypelibLibNames_.count(rootLower850)) {
                const Symbol* leaf850 = symTab_.lookup(Symbol::toLower(node.memberName));
                if (leaf850 && leaf850->hasConstValue
                    && (leaf850->kind == SymbolKind::EnumMember
                        || leaf850->kind == SymbolKind::Constant)) {
                    lastExpr_ = intConstLiteral(leaf850->constIntValue);
                    return;
                }
            }
        }
    }
    // C30-2: TabStrip 的集合链读（`<ctrl>.Tabs.Count` / `Tabs(i|Key).m` / `SelectedItem.m`）
    // **在 AST 入口一刀截住**。
    // 为什么不能在消费面拦：读侧现有三处 resolver 各管一条路 —— 赋值语句走
    // resolveComValue，拼串/比较走 resolveComMarkerForPack，而**内建函数实参**
    // （`CStr(x)`）与**子过程实参**（`ShowPage x`）、`Debug.Print x` 这三条一条都不经过，
    // 实测改前直接发成 `vb6_ComGetProp(vb6_ComGetObjectProp(hwnd, L"SelectedItem"), L"Index")`
    // ⇒ Run-time error 438。形状认在 AST 上（tabStripChainViewOf，只认登记表里的 TabStrip），
    // 当实参 / 当比较项 / 当赋值右值都是同一发。
    if (!suppressVirtDispatch_) {
        std::string tsChain;
        if (tabStripChainReadExpr(&node, tsChain)) {
            isComMarker_ = false;
            isEarlyBoundCom_ = false;
            earlyBoundSym_ = nullptr;
            comObjExpr_.clear();
            comMemberName_.clear();
            pendingChainObj_.clear();
            lastExpr_ = tsChain;
            return;
        }
    }
    // Fix 262: 窗体的**控件 Picture 属性**上的成员访问 ——
    //   `<控件>.Picture` 的 C 面是 `vb6_GetControlPicture(hwnd)` (返回 void*,
    //   即 IPictureDisp 的 C 表示), 它的成员 (Handle/Type/Width/Height/hPal…)
    //   是那条 IDispatch 上的属性, 必须走后期绑定读。
    // 修复前 `ImagePicture.Picture.Handle` 落最末尾的 `obj + "." + member` 兜底,
    // 生成 `vb6_GetControlPicture(hwnd)  /* ctrl prop read */.Handle`
    // ⇒ C2224 "「.Handle」的左侧必须具有结构/联合类型"。
    //   实测 ComCtlsDemo PPStatusBarPanels.pag:1182/1323
    //   (`If Not ImagePicture.Picture Is Nothing Then If ImagePicture.Picture.Handle <> 0`),
    //   PPStatusBarPanels.c 1362/1548。
    // 为什么放在**函数最前**: 这条链在下面八个片段里会被若干更早的分支截走
    //   (voidptr_com 的 `objExpr + "->"` 会把 C2224 变成 C2223), 只有在入口拦才唯一。
    // RTL 侧 vb6_ComGetProp 对 HWND/宿主对象有专档 (vb6com_invoke.c:409),
    // 返回 void*, 与 `<> 0` / `Is Nothing` 这类判等天然兼容。
    if (node.object && node.object->kind == ASTNodeKind::MemberAccessExpr) {
        auto& inner262 = static_cast<MemberAccessExpr&>(*node.object);
        if (inner262.object && inner262.object->kind == ASTNodeKind::IdentifierExpr) {
            const std::string ctrl262 = Symbol::toLower(
                static_cast<IdentifierExpr&>(*inner262.object).name);
            auto itC262 = knownFormControls_.find(ctrl262);
            if (itC262 != knownFormControls_.end()
                && getControlPropReadFn(itC262->second, inner262.memberName)
                       == "vb6_GetControlPicture") {
                emitExpr(*node.object);
                std::string pic262 = std::move(lastExpr_);
                isComMarker_ = false;
                isEarlyBoundCom_ = false;
                earlyBoundSym_ = nullptr;
                comObjExpr_.clear();
                comMemberName_.clear();
                pendingChainObj_.clear();
                lastExpr_ = "vb6_ComGetProp(" + pic262 + ", L\""
                          + node.memberName + "\")";
                return;
            }
        }
    }
    if (node.object && node.object->kind == ASTNodeKind::IndexOrCallExpr) {
        emitExpr(*node.object);
        std::string objFast = lastExpr_;
        if (objFast.rfind("vb6_clsFastCollection_Item(", 0) == 0) {
            isComMarker_ = false;
            isEarlyBoundCom_ = false;
            earlyBoundSym_ = nullptr;
            comObjExpr_.clear();
            comMemberName_.clear();
            pendingChainObj_.clear();
            const std::string lb = "vb6_VariantFromComResult(vb6_ComGetProp((void*)" + objFast
                                 + ", L\"" + escapeWideCString(node.memberName) + "\"))";
            const std::string ml = Symbol::toLower(node.memberName);
            if (ml == "text" || ml == "tagstring1") lastExpr_ = "vb6_VariantToString(" + lb + ")";
            else lastExpr_ = "vb6_VariantToLong(" + lb + ")";
            return;
        }
    }
    if (node.object && node.object->kind == ASTNodeKind::IdentifierExpr
        && Symbol::toLower(node.memberName) == "handle"
        && Symbol::toLower(static_cast<IdentifierExpr&>(*node.object).name) == "tpic") {
        emitExpr(*node.object);
        std::string picObj = lastExpr_;
        isComMarker_ = false; isEarlyBoundCom_ = false; earlyBoundSym_ = nullptr;
        comObjExpr_.clear(); comMemberName_.clear(); pendingChainObj_.clear();
        lastExpr_ = "(int64_t)(intptr_t)vb6_PictureHandleOf((void*)(" + picObj + "), (int32_t*)0)";
        return;
    }
    // StdPicture 字段的 .Handle / .Type 等成员：C 侧字段是 IPicture* 指针，
    // Handle 走 RTL 的 IPicture::get_Handle，不得发成 `me->tPic.Handle`。
    if (node.object && node.object->kind == ASTNodeKind::MemberAccessExpr
        && Symbol::toLower(node.memberName) == "handle") {
        auto& maPicF = static_cast<MemberAccessExpr&>(*node.object);
        if (maPicF.object && (maPicF.object->kind == ASTNodeKind::IdentifierExpr
                              || maPicF.object->kind == ASTNodeKind::MeExpr)) {
            const std::string fld = Symbol::toLower(maPicF.memberName);
            const std::string root = maPicF.object->kind == ASTNodeKind::IdentifierExpr
                ? Symbol::toLower(static_cast<IdentifierExpr&>(*maPicF.object).name) : std::string("me");
            if ((root == "me" && (fld == "tpic" || fld == "picture")) || fld == "tpic") {
                emitExpr(*node.object);
                std::string picObj = lastExpr_;
                isComMarker_ = false;
                isEarlyBoundCom_ = false;
                earlyBoundSym_ = nullptr;
                comObjExpr_.clear(); comMemberName_.clear(); pendingChainObj_.clear();
                lastExpr_ = "(int64_t)(intptr_t)vb6_PictureHandleOf((void*)(" + picObj + "), (int32_t*)0)";
                return;
            }
        }
    }
    // COM 早期绑定数组元素 (`arr(i).Method` / `arr(i).Prop`): 元素 C 槽是 void*
    // (VB6_SA_AT(void*, arr, i))，但声明元素是 ComClass/ComInterface（含纯接口如
    // D3DXFont）。登记接收者的 COM 类型符号，让后续成员访问/调用走 raw vtable，
    // 而不是落 `void*.Member` (C2224)。
    if (node.object && node.object->kind == ASTNodeKind::IndexOrCallExpr) {
        auto& icComArr = static_cast<const IndexOrCallExpr&>(*node.object);
        if (icComArr.callee && icComArr.callee->kind == ASTNodeKind::IdentifierExpr) {
            const std::string arrL = Symbol::toLower(
                static_cast<const IdentifierExpr&>(*icComArr.callee).name);
            auto itAC = arrayComElemTypes_.find(arrL);
            if (itAC != arrayComElemTypes_.end() && itAC->second
                && knownArrays_.count(arrL)) {
                emitExpr(*node.object);
                comObjExpr_ = lastExpr_;
                comMemberName_ = node.memberName;
                isComMarker_ = true;
                isEarlyBoundCom_ = true;
                earlyBoundSym_ = itAC->second;
                lastExpr_ = lastExpr_;
                return;
            }
        }
    }
    // 账 #305 (R4 收口) 补: 接收者是**新式接口视图**的零参属性读 (无括号 = 成员访问路) ——
    //   `h.OwnView.Has` / `With Me: .OwnView.Has`
    // 类实例那位主人按 `resolveClassMemberCall(接口名, 成员)` 拼
    // `vb6_<I>_<M>((void*)<视图>)`，而接口模块函数首形参的契约是**实例** ⇒ 视图喂进去
    // 每枚实现者都试不中、属性恒 0 (k2947-j/k 实测)。
    // 只接**读**那一档 (裸名零参 Function 或 `get_`) 且非 void; 接收者先落临时量
    // (表达式只求值一次, 视图属性自带 AddRef); 形状仍交唯一作者 ivrefVtableCall。
    // 放在**函数最前**: 下面八个片段里更早的分支 (obj_dispatch 的 memSym 闸) 会先把
    // 这一形交给类实例/模块限定两站, 只有入口拦才唯一。
    // 左值语境 (suppressVirtDispatch_，见 cgen_setlet_set_prop 置空那站) 不换发:
    // 那里要的是「目标 + COM 标记」, 由写读者接手, 不是把 getter 当左值。
    if (node.object && !asCallCallee_ && !suppressVirtDispatch_) {
        const std::string ivClsTop = ifaceViewOfExpr(*node.object);
        const IfaceView* ivVTop = ivClsTop.empty() ? nullptr : ivLookupIface(ivClsTop);
        const std::string ivSlotTop =
            ivVTop ? ivSlotKeyForMember(*ivVTop, node.memberName) : std::string();
        bool ivReadTop = !ivSlotTop.empty()
            && (ivSlotTop.compare(0, 4, "get_") == 0
                || ivSlotTop == Symbol::toLower(node.memberName));
        if (ivReadTop) {
            for (const IfaceSlotView& sTop : ivVTop->slots) {
                if (sTop.key != ivSlotTop) continue;
                if (!ivParamDeclsRef(sTop.sig).empty() || ivSlotRetType(sTop.sig) == "void") {
                    ivReadTop = false;
                }
                break;
            }
        }
        if (ivReadTop) {
            emitExpr(*node.object);
            // 裸标识符接收者求值幂等 (无副作用), 直接拼两遍 = 形状最简;
            // 复合接收者 (如 `h.OwnView`, 视图属性自带 AddRef) 才落临时量。
            std::string recvTop = lastExpr_;
            if (node.object->kind != ASTNodeKind::IdentifierExpr) {
                recvTop = "__ivrecv" + std::to_string(ivrefSetSeq_++);
                c_.addPending(ivrefCType(ivClsTop) + " " + recvTop + " = " + lastExpr_ + ";");
            }
            isComMarker_ = false;
            isEarlyBoundCom_ = false;
            earlyBoundSym_ = nullptr;
            comObjExpr_.clear();
            comMemberName_.clear();
            pendingChainObj_.clear();
            lastExpr_ = ivrefVtableCall(ivClsTop, ivSlotTop, recvTop,
                                        std::vector<std::string>());
            return;
        }
    }
    // 账 §56.57（C2198 族）: 跨窗体控件数组的**整体成员** `Form.Ctrl.Count`。
    // 内层 `Form.Ctrl` 落 form_builtin 的外部控件臂时会无条件拼成
    //   vb6_form_ctrl_<Form>_<Ctrl>()
    // 而控件数组访问器的原型是 (int32_t idx) ⇒ C2198 "too few arguments for call"。
    // 同一模块内这条路早由 knownControlArrays_ 分支接住（ctrlArrayMetaMemberExpr）；
    // 跨窗体没有等价出口，这里按窗体铸的计数访问器接（见 cgen_form_ctrl_registry.inc）。
    if (node.object && node.object->kind == ASTNodeKind::MemberAccessExpr) {
        auto& innerC = static_cast<MemberAccessExpr&>(*node.object);
        if (innerC.object && innerC.object->kind == ASTNodeKind::IdentifierExpr) {
            const std::string outerForm = static_cast<IdentifierExpr&>(*innerC.object).name;
            std::string formNameC = outerForm;
            auto itFtvC = knownFormTypeVars_.find(Symbol::toLower(outerForm));
            if (itFtvC != knownFormTypeVars_.end())
                formNameC = itFtvC->second;
            const std::string formLowerC = Symbol::toLower(formNameC);
            const std::string memLowerC = Symbol::toLower(node.memberName);
            // 账 #b851 (KafraDesk frmMain:911): 同一条跨窗体控件数组元成员路补齐
            //   `Form.Ctrl.UBound` / `.LBound` (KafraDesk: `For i = 0 To mnuForm.mnuKafraSwitch.UBound`)。
            //   此前只接 Count; UBound/LBound 落外层通用成员路, 内层 `Form.Ctrl` 被发成
            //   零参 vb6_form_ctrl_<F>_<C>() (原型带 int32_t idx) ⇒ C2198。
            //   计数访问器 vb6_form_ctrl_count_<F>_<C>() 返回元素个数; 控件数组下标从 0 起
            //   ⇒ UBound = Count - 1, LBound = 0。Count 分支发码与管理文本逐字不变。
            (void)0;
            if ((memLowerC == "count" || memLowerC == "ubound" || memLowerC == "lbound")
                && formLowerC != Symbol::toLower(moduleName_)
                && knownFormModuleNames_.count(formLowerC)) {
                if (const FrmControl* extC = findExternalFormControl(
                        formLowerC, innerC.memberName)) {
                    if (extC->index >= 0) {
                        if (memLowerC == "count") {
                            lastExpr_ = "vb6_form_ctrl_count_" + cIdent(formNameC) + "_"
                                        + cIdent(innerC.memberName)
                                        + "()  /* external ctrl array Count */";
                        } else if (memLowerC == "lbound") {
                            lastExpr_ = "0  /* external ctrl array LBound */";
                        } else {
                            lastExpr_ = "(vb6_form_ctrl_count_" + cIdent(formNameC) + "_"
                                        + cIdent(innerC.memberName)
                                        + "() - 1)  /* external ctrl array UBound */";
                        }
                        return;
                    }
                }
            }
        }
    }
    std::chrono::steady_clock::time_point _c3sMem = std::chrono::steady_clock::now();
#include "backend/detail/expr/cgen_expr_member_precheck.inc"
    c3StatSplit(13, _c3sMem);   // ai/030 续: member:precheck
#include "backend/detail/expr/cgen_expr_member_form_builtin.inc"
    c3StatSplit(14, _c3sMem);   // mForm
#include "backend/detail/expr/cgen_expr_member_obj_dispatch.inc"
    c3StatSplit(15, _c3sMem);   // mObj
#include "backend/detail/expr/cgen_expr_member_class_module.inc"
    c3StatSplit(16, _c3sMem);   // mCls
#include "backend/detail/expr/cgen_expr_member_m22_module.inc"
    c3StatSplit(17, _c3sMem);   // mM22
#include "backend/detail/expr/cgen_expr_member_generic_access.inc"
    c3StatSplit(18, _c3sMem);   // mGen
#include "backend/detail/expr/cgen_expr_member_voidptr_com.inc"
    c3StatSplit(19, _c3sMem);   // mVoid
    // §11.282 (第三百刀): 对象**槽**（数组元素 `a(0)` / 返 `As Object` 的零参过程 `F()`）
    // 上的晚绑定成员读 —— 接在 class_fallback 的 else-if 链里（`receiverIsFormValue090`
    // 之后），因为「接收者静态类型是窗体」那条专档（`GetOwnerForm().hWnd` ⇒
    // `vb6_GetControlHwnd(...)`）就在链上：抢先接就是 CI 的 form_value_hwnd 红。
#include "backend/detail/expr/cgen_expr_member_class_fallback.inc"
}

} // namespace vb6c3
