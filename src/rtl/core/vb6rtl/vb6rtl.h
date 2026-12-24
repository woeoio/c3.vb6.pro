#pragma once
// vb6rtl.h - VB6 运行时库公共头（伞头）
// 为 C 代码生成器提供 VB6 基本类型与运行时函数的 C 声明。
// 2026-09-17 按家族拆为 7 个子头，本文件只负责按依赖顺序 include；
// 生成代码（cgen_base/cgen_util）与 RTL 源（vb6rtl.c）都只 include 本文件。
//
// 依赖顺序（勿调整，与拆分前的单文件顺序一致）：
//   base -> bstr -> variant -> builtin -> array -> class_com -> runtime

#include "vb6rtl_base.h"
#include "vb6rtl_bstr.h"
#include "vb6rtl_variant.h"
#include "vb6rtl_builtin.h"
#include "vb6rtl_array.h"
#include "vb6rtl_class_com.h"
#include "vb6rtl_runtime.h"
#include "vb6rtl_userctl.h"  // Fix 105: UserControl/Ambient/Extender/PropertyPage 宿主
// 账 #399 扩展: 标准模块 (.bas) 里的 `As <标准控件类>` 形参现在会直连窗体/控件 RTL
// (vb6_Form_Line/Circle/Point、vb6_ControlPrint/TextWidth、属性 getter/setter 等)。
// 普通模块前奏只含 vb6rtl.h (不含 vb6forms.h) —— 不在这里补声明的话，这些调用会落到
// C 的隐式声明：x86 下 double 形参按 int 传导致绘制无效，x64 下整组寄存器错位。
// 放在伞头末尾：vb6forms.h 自包含（窗体前奏本来就先于 vb6rtl.h include 它），
// 且此处 vb6rtl 基础类型已齐；生成码文本零变化，只补齐编译单元可见的原型。
#include "vb6forms.h"

/* blade-458: raw companion IVbCollection dispatch. Handles C3's internal
 * vb6forms Collection object and falls back to the COM vtable for external
 * native Collection instances. Slot numbers are absolute vtable slots. */
int32_t vb6_IVbCollectionRawCall(void* coll, int32_t slot,
                                 void* a0, void* a1, void* a2, void* a3);
