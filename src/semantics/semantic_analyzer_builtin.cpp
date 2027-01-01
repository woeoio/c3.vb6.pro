#include "semantics/semantic_analyzer.hpp"
#include <algorithm>
#include <cctype>
#include <tuple>
#include <initializer_list>
#include "semantics/semantic_analyzer_internal.h"
#include "common/vbrun_enums.hpp"
#include "common/vba_enums.hpp"

namespace vb6c3 {

// --- semantic_analyzer_builtin.cpp: 内置函数/常量注册 (registerBuiltins) ---
//
// 2026-09-17 拆分：原 795 行单文件（其中 registerBuiltins 函数体 780 行）拆为
//   本文件（伞文件）                —— 前置说明 + registerBuiltins 函数骨架
//   builtin/builtin_consts.inc      —— 基础常量（MsgBox/颜色/字符串/布尔/杂项 + 键码，原 14~297 行）
//   builtin/builtin_consts_ext.inc  —— P21-25 / P22 / P23-04 扩展常量（原 298~503 行）
//   builtin/builtin_funcs.inc       —— 内置对象 + 内置函数注册（原 504~793 行）
// 三个 .inc 是「函数体片段」，在 registerBuiltins() 函数体内被 #include（C++ 允许），
// 故不用 .cpp/.hpp 后缀 —— 它们不是独立编译单元，单独 include 会编译不过。
// 片段内容逐行未改（含局部 lambda 与局部常量），注册顺序不变 → 零行为改动。

// 2026-12 性能: 内建符号 (571 常量 + 171 函数/对象) 只在一张共享 SymbolTable 里造一次,
// 各模块通过 SymbolTable::sharedScope 回退查 (链路: 模块本地 → 内建 → 类型库)。
// 旧实现每模块 registerBuiltins 一次, PhotoDemon 539 模块 ≈ 40 万枚 Symbol。
void registerVb6Builtins(SymbolTable& tab) {
#include "semantics/builtin/builtin_consts.inc"
#include "semantics/builtin/builtin_consts_ext.inc"
#include "semantics/builtin/builtin_funcs.inc"

    // VBRUN type library enums (msvbvm60.dll TYPELIB resource #3): register every enum as a
    // builtin EnumType symbol. This makes qualified Enum.Member known to the semantic layer
    // (no VB3001) and lets codegen fold it through enumMemberValues; VBRUN.<Enum>.<Member>
    // is resolved by the same table (common/vbrun_enums.hpp). Single authority: 62 enums /
    // 593 members, values taken from the resource #3 VAR_DESCs.
    for (const VbrunEnumDef& ed : kVbrunEnums) {
        auto es = std::make_unique<Symbol>(SymbolKind::EnumType, ed.name,
                                           Vb6Type::Long, SourceLocation{}, AccessLevel::Public);
        es->isBuiltin = true;
        for (std::size_t mi = 0; mi < ed.memberCount; ++mi) {
            es->enumMemberNames.push_back(ed.members[mi].name);
            es->enumMemberValues[Symbol::toLower(ed.members[mi].name)] = ed.members[mi].value;
        }
        tab.define(std::move(es));
    }

    // VBA type library enums (msvbvm60.dll TYPELIB resource #1): same contract as the
    // VBRUN block above. Single authority: common/vba_enums.hpp, 14 enums / 117 members.
    // Bare constants for all members live in builtin_consts{,_ext}.inc; VBA.<Enum>.<Member>
    // is folded in cgen_expr_member.cpp through vbaEnumMemberValue().
    for (const VbaEnumDef& ed : kVbaEnums) {
        auto es = std::make_unique<Symbol>(SymbolKind::EnumType, ed.name,
                                           Vb6Type::Long, SourceLocation{}, AccessLevel::Public);
        es->isBuiltin = true;
        for (std::size_t mi = 0; mi < ed.memberCount; ++mi) {
            es->enumMemberNames.push_back(ed.members[mi].name);
            es->enumMemberValues[Symbol::toLower(ed.members[mi].name)] = ed.members[mi].value;
        }
        tab.define(std::move(es));
    }
}

void SemanticAnalyzer::registerBuiltins() {
    registerVb6Builtins(symTab_);
}
} // namespace vb6c3
