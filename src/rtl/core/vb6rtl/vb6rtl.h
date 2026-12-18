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

/* blade-458: VBWebView2Impl.tlb record types (Win32-compatible layout). */
typedef struct vb6_type_APIRECT {
    int32_t Left;
    int32_t Top;
    int32_t Right;
    int32_t Bottom;
} vb6_type_APIRECT;
typedef struct vb6_type_APIPOINT {
    int32_t x;
    int32_t y;
} vb6_type_APIPOINT;

/* blade-458: raw companion IVbCollection dispatch. Handles C3's internal
 * vb6forms Collection object and falls back to the COM vtable for external
 * native Collection instances. Slot numbers are absolute vtable slots. */
int32_t vb6_IVbCollectionRawCall(void* coll, int32_t slot,
                                 void* a0, void* a1, void* a2, void* a3);
