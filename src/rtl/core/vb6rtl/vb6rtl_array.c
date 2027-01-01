// vb6rtl_array.c - VB6 运行时库: 数组家族：SAFEARRAY 一维与多维实现
// 2026-09-17 从 src/rtl/core/vb6rtl/vb6rtl.c 按家族拆出（纯搬移，逐行未改）:
//   原第 3183~3373 行
//   原第 3374~3617 行

#include "vb6rtl.h"
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <math.h>
#include <stdarg.h>
#include <wchar.h>
#include <wctype.h>
#include <time.h>
#ifdef _WIN32
#include <direct.h>
#include <io.h>
#include <oleauto.h>
#include <olectl.h>
#include <windows.h>
#include <intrin.h>   /* _ReturnAddress (越界探针: 打印调用点 RVA, 可对 -g 的 .map 符号化) */
#endif

// P24-08: MessageBoxW (user32) + GetConsoleWindow (kernel32)
#pragma comment(lib, "user32.lib")
#pragma comment(lib, "kernel32.lib")

// ============================================================
// SAFEARRAY - VB6 数组实现
// ============================================================

// 安全数组元素大小表
// 账 #305 §B150 (第四十刀): 这张表以前是 array.c 的内部细节, 现在**晚绑定槽的多维读**也要问它
// —— 步长由元素类型决定这一件事不允许有第二份答案。改名 (vb6_sa_ → vb6_Sa_) 与 public 化一次做完。
int32_t vb6_SaElemSize(vb6_safearray_elemtype t) {
    switch (t) {
        case vb6_sa_bool:    return (int32_t)sizeof(int16_t);
        case vb6_sa_byte:    return (int32_t)sizeof(uint8_t);
        case vb6_sa_int:     return (int32_t)sizeof(int16_t);
        case vb6_sa_long:    return (int32_t)sizeof(int32_t);
        case vb6_sa_single:  return (int32_t)sizeof(float);
        case vb6_sa_double:  return (int32_t)sizeof(double);
        case vb6_sa_bstr:    return (int32_t)sizeof(BSTR);
        case vb6_sa_variant: return (int32_t)sizeof(vb6_VARIANT);
        case vb6_sa_ptr:     return (int32_t)sizeof(void*);
        case vb6_sa_currency: return (int32_t)sizeof(int64_t);  /* P1-9修复: VB6 Currency = 8bytes */
        case vb6_sa_date:    return (int32_t)sizeof(double);    /* 账 §11.181: 与 vb6_sa_double 同宽 */
        case vb6_sa_udt:     return 0;  /* UDT: elemSize set externally, cannot determine here */
        default:             return 4;
    }
}

// 账 #305 §B155 格①（第四十六刀）: 「这枚数组是哪一档」。上面那张表答「一格多宽」，这张答
// 「VB6 叫它什么」—— 两张表并排住，是因为它们吃同一个枚举、也必须同一时刻一起改。
// 认不出的档回落 variant：empty = 没建过（改前所有档位也都答 variant），udt = VB6 那一侧没有
// 「把 UDT 数组装进 Variant」的可抄口径（§B159 记着）。ptr 交 vtDispatch = VB6 的 vbObject(9)。
// 账 #305 §B159（第五十刀）：上面那张表的方向反过来 —— Windows 的 VARENUM → 我们的元素枚举。
// 与尺寸表、档表同一族：三张表吃同一个枚举，改一档要三张一起改，而且只许在这里改。
// 认不出的档回落 vb6_sa_variant（= 改前 vb6rtl_com.c 那两份手抄 switch 的 default 答案，
// 行为不动）；元素宽度一律交回 vb6_SaElemSize，不在这里第二次答「一格多宽」。
vb6_safearray_elemtype vb6_SaElemTypeFromVt(VARTYPE comVt) {
    switch (comVt) {
        case VT_BOOL:    return vb6_sa_bool;
        case VT_UI1:     return vb6_sa_byte;
        case VT_I2:      return vb6_sa_int;
        case VT_I4:      return vb6_sa_long;
        case VT_R4:      return vb6_sa_single;
        case VT_R8:      return vb6_sa_double;
        case VT_DATE:    return vb6_sa_date;      /* 账 §11.181: 日期档 —— 以前落 default 变 Variant */
        case VT_BSTR:    return vb6_sa_bstr;
        case VT_VARIANT: return vb6_sa_variant;
        case VT_I8:      return vb6_sa_variant;   /* 枚举里没有 64 位整数档 (§B155 记着) */
        default:         return vb6_sa_variant;
    }
}

int32_t vb6_SaVtFromElemType(vb6_safearray_elemtype t) {
    switch (t) {
        case vb6_sa_bool:     return (int32_t)vb6_vtBoolean;     /* 11 */
        case vb6_sa_byte:     return (int32_t)vb6_vtByte;        /* 17 */
        case vb6_sa_int:      return (int32_t)vb6_vtInteger;     /* 2  */
        case vb6_sa_long:     return (int32_t)vb6_vtLong;        /* 3  */
        case vb6_sa_single:   return (int32_t)vb6_vtSingle;      /* 4  */
        case vb6_sa_double:   return (int32_t)vb6_vtDouble;      /* 5  */
        case vb6_sa_bstr:     return (int32_t)vb6_vtBSTR;        /* 8  */
        case vb6_sa_variant:  return (int32_t)vb6_vtVariant;     /* 12 */
        case vb6_sa_ptr:      return (int32_t)vb6_vtDispatch;    /* 9  = VB6 的 vbObject */
        case vb6_sa_currency: return (int32_t)vb6_vtCurrency;    /* 6  */
        case vb6_sa_date:     return (int32_t)vb6_vtDate;        /* 7  */
        default:              return (int32_t)vb6_vtVariant;     /* empty / udt */
    }
}

// 装箱那一句的落点（声明在 vb6rtl_variant.h —— 那边看不见两套描述符）。手里只有 void*，先认载体:
// 1D 描述符由 `vb6_SaIs1D` 认（cDims==1 + fFeatures==VB6_SA1D_FFEATURES，见 vb6rtl_array.h），
// ND 描述符首字段是秩数 1..16。⚠ 首字段**不再是**魔数 0x5A1D（那条口径已随 `signature`
// 字段一起撤掉），判载体必须走 `vb6_SaIs1D`，与 vb6rtl_string.c / vb6rtl_com.c 同形。
// NULL（从没 ReDim / 已被 Erase）与认不出的载体都交回改前的答案 (vtArray|vtVariant)，不猜。
int32_t vb6_SaVtOfArrayPtr(const void* arrV) {
    if (!arrV) return (int32_t)(vb6_vtArray | vb6_vtVariant);
    if (vb6_SaIs1D(arrV)) {
        const vb6_SafeArray1D* a1 = (const vb6_SafeArray1D*)arrV;
        return (int32_t)(vb6_vtArray | vb6_SaVtFromElemType(a1->elemType));
    }
    const vb6_SafeArrayND* nd = (const vb6_SafeArrayND*)arrV;
    if (nd->cDims >= 1 && nd->cDims <= 16)
        return (int32_t)(vb6_vtArray | vb6_SaVtFromElemType(nd->elemType));
    return (int32_t)(vb6_vtArray | vb6_vtVariant);
}

vb6_SafeArray1D* vb6_SafeArrayCreate1D(vb6_safearray_elemtype elemType,
    int32_t lBound, int32_t uBound) {
    vb6_SafeArray1D* arr = (vb6_SafeArray1D*)calloc(1, sizeof(vb6_SafeArray1D));
    if (!arr) return NULL;
    vb6_Sa1DInit(arr);  /* cDims/fFeatures —— 与 OLE SAFEARRAY 同布局, 见 vb6rtl_array.h */
    arr->elemType = elemType;
    arr->elemSize = vb6_SaElemSize(elemType);
    arr->lBound = lBound;
    arr->uBound = uBound;
    arr->count = uBound - lBound + 1;
    arr->isDynamic = 0;
    if (arr->count > 0) {
        arr->data = calloc((size_t)arr->count, (size_t)arr->elemSize);
    }
    return arr;
}

vb6_SafeArray1D* vb6_SafeArrayReDim1D(vb6_safearray_elemtype elemType,
    int32_t lBound, int32_t uBound) {
    vb6_SafeArray1D* arr = vb6_SafeArrayCreate1D(elemType, lBound, uBound);
    if (arr) arr->isDynamic = 1;
    return arr;
}

/* 未分配数组的占位描述符: 全 0 (cDims=0)。静态、只读 —— 释放路径必须跳过它。
   真机 (2026-12-07 探针 p_arrinit): 未初始化数组装进 **ByRef Variant 实参** 时,
   VarPtr(v)+8 读到**非空**指针, 该地址首 4 字节为 0 (cDims=0); 而 `v = a` 的赋值档
   读到的是 0。VB_Hacks.IsArrayInitialized 的第二次 GetMem4 正是靠这个非空指针
   读 0 才不 AV —— msvbvm60 的 GetMem4(0) 自己会崩, 不能靠桩兜底。 */
static vb6_SafeArray1D g_vb6_SaUninit;
static vb6_SafeArray1D* vb6_SaUninitPlaceholder(void) { return &g_vb6_SaUninit; }
static int vb6_SaIsUninit(const vb6_SafeArray1D* a) { return !a || a->cDims == 0; }

/* filterList 刀: Variant 目标的 ReDim 保留档。
   VB6 里 ReDim 改不了数组的**元素类型** —— `Sub push(ary, v)` 的 `ReDim ary(0)` 在
   ary 持着调用方的 String() 时仍是 String()。C 侧旧口径写死 vb6_sa_variant，
   调用方（`Dim f() As String`）拿回去之后按 BSTR 步长读到的就是别的槽。
   旧描述符由本函数销毁，调用方不要再 Destroy 一次 (与旧的非 preserve 那发等价)。 */
vb6_SafeArray1D* vb6_SafeArrayReDim1D_Keep(vb6_SafeArray1D* arr,
    int32_t lBound, int32_t uBound) {
    vb6_safearray_elemtype t = arr ? arr->elemType : vb6_sa_variant;
    if (t == vb6_sa_udt) t = vb6_sa_variant;  /* UDT 尺寸只在描述符里, 这条路不接 */
    vb6_SafeArray1D* fresh = vb6_SafeArrayReDim1D(t, lBound, uBound);
    if (arr && arr != fresh) vb6_SafeArrayDestroy1D(arr);
    return fresh;
}

/* filterList 刀: Variant 目标的 ReDim —— 元素档认三处:
     ① 描述符在 → 问描述符 (权威)
     ② 描述符不在但**标签**带着元素码 → 问标签 (`Dim f() As String` 未分配时，
        调用点用 vb6_VariantArrayTyped 装箱，VT_BSTR 就在标签里)
     ③ 都没有 → variant 兜底 (旧口径)
   VB6 不允许 ReDim 改掉数组的元素类型，而旧口径对 Variant 目标写死 variant：
   filterList 的 `Sub push(ary, v)` 于是把调用方的 String() 变成 Variant()，
   调用方 `For Each x In f` 按 BSTR 步长读 → AV 0x4。
   `ReDim` 与 `ReDim Preserve` 共用这一份判定；标签一律按元素档重打。 */
static vb6_safearray_elemtype vb6_SaElemTypeOfVariantTarget(vb6_VARIANT* v, vb6_SafeArray1D* arr) {
    if (arr && arr->cDims == 1) return arr->elemType;
    if (v && ((uint16_t)v->vt & (uint16_t)vb6_vtArray)) {
        VARTYPE e = (VARTYPE)((uint16_t)v->vt & ~(uint16_t)vb6_vtArray);
        if (e != VT_EMPTY) return vb6_SaElemTypeFromVt(e);
    }
    return vb6_sa_variant;
}

void vb6_VariantArrayReDimPreserve(vb6_VARIANT* v, int32_t lBound, int32_t uBound) {
    if (!v) return;
    vb6_SafeArray1D* arr = ((uint16_t)v->vt & (uint16_t)vb6_vtArray) ? v->parray : NULL;
    if (vb6_SaIsUninit(arr)) arr = NULL;
    vb6_safearray_elemtype t = vb6_SaElemTypeOfVariantTarget(v, arr);
    if (t == vb6_sa_udt) t = vb6_sa_variant;
    arr = vb6_SafeArrayReDimPreserve1D_T(t, arr, lBound, uBound);
    v->vt = (vb6_vartype)((uint16_t)vb6_vtArray | (uint16_t)vb6_SaVtFromElemType(t));
    v->parray = arr;
}

void vb6_VariantArrayReDim(vb6_VARIANT* v, int32_t lBound, int32_t uBound) {
    if (!v) return;
    vb6_SafeArray1D* arr = ((uint16_t)v->vt & (uint16_t)vb6_vtArray) ? v->parray : NULL;
    if (vb6_SaIsUninit(arr)) arr = NULL;
    vb6_safearray_elemtype t = vb6_SaElemTypeOfVariantTarget(v, arr);
    if (t == vb6_sa_udt) t = vb6_sa_variant;
    vb6_SafeArray1D* fresh = vb6_SafeArrayReDim1D(t, lBound, uBound);
    if (arr && arr != fresh) vb6_SafeArrayDestroy1D(arr);
    v->vt = (vb6_vartype)((uint16_t)vb6_vtArray | (uint16_t)vb6_SaVtFromElemType(t));
    v->parray = fresh;
}

// §11.232 (第二百五十刀): 定长串数组的出厂值。元素是 BSTR 槽, 初值 = N 个 NUL
// (与标量 vb6_BSTR_FixedSTR 同一口径, 真机 P363 C1: Len=5 / Asc=0)。data 是 calloc
// 出来的, 槽里本来是 NULL, 所以这里直接写, 不需要先 free。
vb6_SafeArray1D* vb6_SafeArrayCreate1D_FixedStr(int32_t lBound, int32_t uBound, int32_t n) {
    vb6_SafeArray1D* arr = vb6_SafeArrayCreate1D(vb6_sa_bstr, lBound, uBound);
    if (!arr || !arr->data) return arr;
    BSTR* slots = (BSTR*)arr->data;
    for (int32_t i = 0; i < arr->count; i++) slots[i] = vb6_BSTR_FixedSTR(n);
    return arr;
}

// §11.232: 多维那一支。ND 的数据块是**连续**的 totalElements 个 elemSize 槽 (见
// vb6_SafeArrayCreateND / DestroyND 的逐元素循环), 所以这里按同一个步长铺。
vb6_SafeArrayND* vb6_SafeArrayCreateND_FixedStr(int32_t dimCount, vb6_SafeArrayBound bounds[], int32_t n) {
    vb6_SafeArrayND* arr = vb6_SafeArrayCreateND(vb6_sa_bstr, dimCount, bounds);
    if (!arr || !arr->data) return arr;
    for (int32_t i = 0; i < arr->totalElements; i++) {
        BSTR* slot = (BSTR*)((char*)arr->data + (size_t)i * (size_t)arr->elemSize);
        *slot = vb6_BSTR_FixedSTR(n);
    }
    return arr;
}

vb6_SafeArray1D* vb6_SafeArrayReDim1D_Udt(int32_t elemSize,
    int32_t lBound, int32_t uBound) {
    vb6_SafeArray1D* arr = (vb6_SafeArray1D*)calloc(1, sizeof(vb6_SafeArray1D));
    if (!arr) return NULL;
    vb6_Sa1DInit(arr);  /* 与 Create1D 同一初始化 */
    arr->elemType = vb6_sa_udt;
    arr->elemSize = elemSize;
    arr->lBound = lBound;
    arr->uBound = uBound;
    arr->count = uBound - lBound + 1;
    arr->isDynamic = 1;
    if (arr->count > 0) {
        arr->data = calloc((size_t)arr->count, (size_t)arr->elemSize);
    }
    return arr;
}

// Fix <vbeclipse> rev3 (2026-09-30): 本函数**收 elemType**。
// 此前签名没有它, arr==NULL 时只能回落 vb6_sa_variant 做兜底, 于是**任何非 Variant
// 数组的首次 ReDim Preserve 都按 variant 步长分配**：
//   `Dim m_Keys() As String` + `ReDim Preserve m_Keys(Idx)`
//     → 按 16 字节(x86) / 24 字节(x64) 每元素分配, 但 codegen 发的
//       `VB6_SA_AT(BSTR, arr, i) = ...` 按 **4 字节**步进 —— 第 i 个"槽"里其实
//       压着别的元素的 BSTR; 且 elemType 被记成 variant, 于是
//       vb6_SafeArrayDestroy1D 走 Variant 分支, 把那些 BSTR 当 bstrVal **二次 free**。
// 实测 play78.exe: 崩在 `List.Contains` 的 `For i = 0 To UBound(m_Keys)` 里,
// 反汇编 = `mov eax,[edx+ecx*4]` + `call StrComp` (rva 0x18f6), 读出垃圾 BSTR。
// codegen 本来就知道元素类型 (mapSaElemType), 现在把它传下来, 运行时不再猜。
vb6_SafeArray1D* vb6_SafeArrayReDimPreserve1D_T(vb6_safearray_elemtype elemType,
    vb6_SafeArray1D* arr, int32_t newLBound, int32_t newUBound) {
    // UDT 不能走这里 (元素尺寸由 sizeof 给, 见 _Udt 入口)。若真传进来 udt,
    // vb6_sa_elem_size 会返回 0 → calloc(n, 0) 拿到一个**非空但零长**的指针,
    // 后续按 VB6_SA_AT(UDT,…) 写入就是纯堆越界。回落 variant (只多分配不少分配)。
    if (elemType == vb6_sa_udt) elemType = vb6_sa_variant;

    // 保留档 (filterList 刀): 「Variant 目标」那一格交进来的哨兵 —— 按载体里已经
    // 躺着的那一档重建。VB6 不允许 ReDim 改掉数组的元素类型, 旧口径写死 variant
    // 会把调用方的 String() 变成 Variant() (实测 push 回写后 `For Each x In f`
    // 按 BSTR 步长读 → AV 0x4)。arr 为空 (首次 ReDim) 仍按 variant。
    if (elemType == vb6_sa_keep) elemType = arr ? arr->elemType : vb6_sa_variant;

    // 首次 ReDim (arr == NULL): 按**调用方给的**元素类型建, 不再猜。
    if (!arr) return vb6_SafeArrayReDim1D(elemType, newLBound, newUBound);

    // 已有数组但元素类型与本次声明不符 (历史按错误尺寸分配过): 数据不可保留,
    // 按正确尺寸重建。这条让"改过的编译器重编旧工程"也能自愈。
    if (elemType != vb6_sa_udt && arr->elemType != vb6_sa_udt
        && arr->elemType != elemType) {
        vb6_SafeArrayDestroy1D(arr);
        return vb6_SafeArrayReDim1D(elemType, newLBound, newUBound);
    }

    int32_t newCount = newUBound - newLBound + 1;
    if (newCount <= 0) {
        vb6_SafeArrayDestroy1D(arr);
        return NULL;
    }

    // 分配新数据区 (零初始化)
    void* newData = calloc((size_t)newCount, (size_t)arr->elemSize);
    if (!newData) return arr;  // 分配失败, 返回原数组

    // 复制旧数据到新区域 (取交集)
    int32_t copyStart = (arr->lBound > newLBound) ? arr->lBound : newLBound;
    int32_t copyEnd   = (arr->uBound < newUBound) ? arr->uBound : newUBound;
    if (copyStart <= copyEnd) {
        int32_t srcOff = copyStart - arr->lBound;
        int32_t dstOff = copyStart - newLBound;
        int32_t copyLen = (copyEnd - copyStart + 1) * arr->elemSize;
        memcpy((char*)newData + dstOff * arr->elemSize,
               (char*)arr->data + srcOff * arr->elemSize,
               (size_t)copyLen);
    }

    // BSTR元素: 旧区域中被丢弃的元素需要释放
    if (arr->elemType == vb6_sa_bstr) {
        for (int32_t i = arr->lBound; i <= arr->uBound; i++) {
            // 在新范围之外的BSTR需要释放
            if (i < newLBound || i > newUBound) {
                BSTR* slot = &VB6_SA_AT(BSTR, arr, i);
                if (*slot) vb6_BSTR_Free(*slot);
            }
        }
    }

    free(arr->data);
    arr->data = newData;
    arr->lBound = newLBound;
    arr->uBound = newUBound;
    arr->count = newCount;
    return arr;
}

// 账 #305 §B218 (甲) 腿⑤ 第四格 (第一百四十八刀): Preserve 那一发**收缩丢尾**的元素出厂。
// 为什么必须多收一枚回调: 工程类实例是**裸结构体指针** (没有 vtable, 类与类不同名),
// RTL 自己认不出该调谁的 Release ⇒ 「谁的 Release 只有调用方知道」这一条与 vb6_SA_ReleaseElements
// 同一口径。丢的是哪些格子也照抄上面 BSTR 那一支的算法 (绝对下标落在新范围之外 = 丢), 两档同源。
// 先清槽再放手 ⇒ 被放手那枚的 Class_Terminate 若回头写这一格, 不会被退第二遍。
// release 为空 / 元素档不是 vb6_sa_ptr / 载体还没建 (首次 ReDim Preserve) ⇒ 一个字都不做 = 旧行为。
vb6_SafeArray1D* vb6_SafeArrayReDimPreserve1D_Tr(vb6_safearray_elemtype elemType,
    vb6_SafeArray1D* arr, int32_t newLBound, int32_t newUBound,
    unsigned long (*release)(void*)) {
    if (arr && release && arr->elemType == vb6_sa_ptr && arr->data) {
        for (int32_t i = arr->lBound; i <= arr->uBound; i++) {
            if (i >= newLBound && i <= newUBound) continue;   // 落在新范围里 = 被搬走的那一枚, 不许退
            void** slot = &VB6_SA_AT(void*, arr, i);
            if (*slot) {
                void* elem = *slot;
                *slot = NULL;
                release(elem);
            }
        }
    }
    return vb6_SafeArrayReDimPreserve1D_T(elemType, arr, newLBound, newUBound);
}

// 兼容入口: 元素类型未知 (无 elemType 形参的老调用点)。按 variant 兜底 ——
// 元素尺寸取最大, 只可能多分配不少分配。**新代码别用这个**。
vb6_SafeArray1D* vb6_SafeArrayReDimPreserve1D(vb6_SafeArray1D* arr,
    int32_t newLBound, int32_t newUBound) {
    return vb6_SafeArrayReDimPreserve1D_T(vb6_sa_variant, arr, newLBound, newUBound);
}

// UDT版ReDim Preserve: 元素尺寸由调用方提供 (sizeof(UDT))。
// 关键修复: 当 arr==NULL 时, 不能回落 vb6_sa_empty(4字节), 否则 UDT 元素写入越界。
// 若 arr 已存在但 elemSize 与本次不符 (曾用错误尺寸分配), 则丢弃旧数据按正确尺寸重建。
vb6_SafeArray1D* vb6_SafeArrayReDimPreserve1D_Udt(int32_t elemSize,
    vb6_SafeArray1D* arr, int32_t newLBound, int32_t newUBound) {
    if (!arr) return vb6_SafeArrayReDim1D_Udt(elemSize, newLBound, newUBound);

    if (arr->elemSize != elemSize) {
        // 旧数组用错误元素尺寸分配 (如历史 4 字节), 数据不可保留, 直接重建
        vb6_SafeArrayDestroy1D(arr);
        return vb6_SafeArrayReDim1D_Udt(elemSize, newLBound, newUBound);
    }

    int32_t newCount = newUBound - newLBound + 1;
    if (newCount <= 0) {
        vb6_SafeArrayDestroy1D(arr);
        return NULL;
    }

    void* newData = calloc((size_t)newCount, (size_t)elemSize);
    if (!newData) return arr;  // 分配失败, 返回原数组

    int32_t copyStart = (arr->lBound > newLBound) ? arr->lBound : newLBound;
    int32_t copyEnd   = (arr->uBound < newUBound) ? arr->uBound : newUBound;
    if (copyStart <= copyEnd) {
        int32_t srcOff = copyStart - arr->lBound;
        int32_t dstOff = copyStart - newLBound;
        int32_t copyLen = (copyEnd - copyStart + 1) * elemSize;
        memcpy((char*)newData + dstOff * elemSize,
               (char*)arr->data + srcOff * elemSize,
               (size_t)copyLen);
    }

    free(arr->data);
    arr->data = newData;
    arr->elemSize = elemSize;
    arr->lBound = newLBound;
    arr->uBound = newUBound;
    arr->count = newCount;
    return arr;
}

void vb6_SafeArrayDestroy1D(vb6_SafeArray1D* arr) {
    if (!arr) return;
    // b982: 多维动态数组在生成码里同样按 vb6_SafeArray1D* 持有 (例如 UDT
    // 成员 Tables() 被声明成 dynamic array member); 生成的 UDT 深拷贝会先
    // clone 再把旧指针交给本出口. 不先按 ND 标记分派就会把 totalElements
    // 当 data 指针 free (取消勾选 Grayscale -> RestoreColorTables 崩溃).
    if (vb6_SaNdIsOurs(arr)) { vb6_SafeArrayDestroyND((vb6_SafeArrayND*)arr); return; }
    // BSTR元素: 逐个释放
    if (arr->elemType == vb6_sa_bstr && arr->data) {
        for (int32_t i = 0; i < arr->count; i++) {
            BSTR* slot = (BSTR*)((char*)arr->data + i * arr->elemSize);
            if (*slot) vb6_BSTR_Free(*slot);
        }
    }
    // vb6_VARIANT元素: 逐个清理BSTR
    if (arr->elemType == vb6_sa_variant && arr->data) {
        for (int32_t i = 0; i < arr->count; i++) {
            vb6_VARIANT* slot = (vb6_VARIANT*)((char*)arr->data + i * arr->elemSize);
            if (slot->vt == vb6_vtBSTR && slot->bstrVal) {
                vb6_BSTR_Free(slot->bstrVal);
            }
        }
    }
    if (arr->data) free(arr->data);
    free(arr);
}

/* 账 §11.179 (第一百九十六刀): 1D 描述符的深副本 —— 见 vb6rtl_array.h 的声明处注释。
   真机 P230 的六档都答「副本」, 而装箱口原来是 `v.parray = _arr` 共用一枚描述符:
   写槽改源 (M1 应为 slot=99/src=11)、写源改槽 (M2 应为 src=55/slot=11)、源被 ReDim
   后槽的界也跟着变 (M6 应为 src_ub=9/slot_ub=2)。
   元素档只分三种走法:
     bstr    另分配一只 (与 Destroy1D 的释放口径**成对**)
     variant 先清成 Empty 再 vb6_VariantCopy (值档 BSTR 另分配; 不搬源槽的指针)
     其余    memcpy —— 标量/Currency(double)/Date(double)/UDT/ptr 都是纯字节
   ptr (本工程类裸实例) 快照照旧只拷指针: 与 Shallow 语义同档, 引用计数与 Terminate
   仍归声明它的那一份数组管 (今天每处数组拷贝都这样, 本刀不改那一口径)。 */
vb6_SafeArray1D* vb6_SaClone1D(const vb6_SafeArray1D* src) {
    if (!src) return NULL;
    vb6_SafeArray1D* d = (vb6_SafeArray1D*)calloc(1, sizeof(vb6_SafeArray1D));
    if (!d) return NULL;
    *d = *src;
    d->fFeatures = (uint16_t)VB6_SA1D_FFEATURES_OWNED;
    d->data = NULL;
    if (!src->data || src->count <= 0 || src->elemSize <= 0) {
        /* 未分配 (ReDim 之前的动态数组) / 空数组: 只在描述符里把界与类型对好 */
        return d;
    }
    size_t bytes = (size_t)src->count * (size_t)src->elemSize;
    d->data = calloc(1, bytes);
    if (!d->data) {
        /* 分配失败: 退成「未分配」形态, 不让半成品冒充有数据的数组 */
        d->count = 0;
        d->uBound = d->lBound - 1;
        return d;
    }
    memcpy(d->data, src->data, bytes);
    if (src->elemType == vb6_sa_bstr) {
        for (int32_t i = 0; i < src->count; i++) {
            BSTR* slot = (BSTR*)((char*)d->data + (size_t)i * (size_t)d->elemSize);
            if (*slot) *slot = vb6_BSTR_FromBSTR(*slot);
        }
    } else if (src->elemType == vb6_sa_variant) {
        for (int32_t i = 0; i < src->count; i++) {
            vb6_VARIANT* dst = (vb6_VARIANT*)((char*)d->data + (size_t)i * (size_t)d->elemSize);
            vb6_VARIANT* s = (vb6_VARIANT*)((char*)src->data + (size_t)i * (size_t)src->elemSize);
            vb6_VARIANT empty = vb6_VariantEmpty();
            *dst = empty;              /* 先清掉 memcpy 搬来的那个指针 */
            vb6_VariantCopy(dst, s);   /* BSTR 另分配 / Dispatch AddRef */
        }
    }
    return d;
}

/* 账 §11.179 (第一百九十六刀): 数组 → Variant 的唯一**装箱口**。
   1D 描述符先深拷一份再装 (副本语义, 见 vb6rtl_array.h 的两枚标记), 该副本带 OWNED 标记,
   随那枚 Variant 一起销毁。ND / 真 SAFEARRAY 照旧借用 —— 多维这一档的拥有权今天仍未定
   (跟 1D 同一道题, 但得先给 vb6_SafeArrayND 找一枚不破布局的标记槽), 记在 §11.179 的背账里。 */
vb6_VARIANT vb6_VariantArrayCopy(void* _arr) {
    if (_arr && vb6_SaIs1D(_arr)) {
        vb6_SafeArray1D* c = vb6_SaClone1D((const vb6_SafeArray1D*)_arr);
        if (c) _arr = c;
    }
    return vb6_VariantArray(_arr);
}

/* 账 §B161 补 (filterList 刀): ByRef Variant 数组实参的**回写**。

   场景: `Private Sub push(ary, Value)` 里 `ReDim Preserve ary(...)` / `ary(UBound) = Value`
   —— VB6 改的就是调用方那一枚数组（filterList 源码原话：this modifies parent ary object）。
   C 侧实参站把数组装成临时 Variant 时走上面的 vb6_VariantArrayCopy（深拷副本），
   被调方 ReDim 的是**副本**，所以调用行之后必须把副本交回调用方槽；
   否则调用方那一格永远不长（实测：push f 后 UBound(f) 报 9，filterList 列头空、0 行）。

   所有权: 交回即转移 —— 返回后 Variant 清成 Empty（随后的 vb6_VariantClear 是空操作）；
   调用方旧描述符与新的不是同一枚就销毁（深拷档恒成立）；被调方把数组 Erase 掉时
   fresh 为 NULL，调用方槽也跟着置空（与 VB6 同口径）。 */
/* 未分配数组的占位描述符与判定 (定义见 vb6_SafeArrayReDim1D_Keep 上方)。 */
void vb6_VariantArrayWriteBack(vb6_VARIANT* v, struct vb6_SafeArray1D** slot) {
    if (!slot) return;
    struct vb6_SafeArray1D* fresh = NULL;
    if (v) {
        if ((uint16_t)v->vt & (uint16_t)vb6_vtArray) fresh = v->parray;
        v->vt = (vb6_vartype)vb6_vtEmpty;
        v->parray = NULL;
    }
    if (vb6_SaIsUninit(fresh)) fresh = NULL;   /* 占位描述符不许交回调用方槽 */
    if (*slot && *slot != fresh) vb6_SafeArrayDestroy1D(*slot);
    *slot = fresh;
}

/* 账 §11.180 (第一百九十七刀): **带类型的装箱口**。参差只在**描述符不在**那一支:
   `Dim dl() As Long` 在 ReDim 之前载体是 NULL, 而真机 (P233) 装进 Variant 后照样答
   `VarType=8195 / IsArray=True / TypeName="Long()"` —— 元素档是**声明**给的, 不是描述符给的。
   此时只写标签 (vt = VT_ARRAY | 元素码), parray 仍 NULL:
     · UBound/LBound 走既有的 `!safeArray` 那一支 ⇒ 抛 9 (真机 A1..A8 全部 /9);
     · VariantArrayGet/Set 的「未分配 ⇒ 9」同理 (§11.177);
     · 不造空描述符: 造了反而得再回答「谁 free 它」「UBound 为什么回 -1 而不报错」。
   有描述符时走 vb6_VariantArrayCopy (深拷副本, §11.179), 此时不看 elemEnum —— 标签问描述符自己。
   ⚠ 标签**不自己查元素档那张表**, 也不新增问 vb6_SaVtOfArrayPtr 的地方 (check_sa_access 的
   A17 把这两枚的调用点数量都钉死了): 先搭一枚只有类型、没有数据的**栈上**描述符, 交给既有
   的装箱口 vb6_VariantArray 拿标签, 再把 parray 清掉 —— 栈上的东西不往外递。 */
vb6_VARIANT vb6_VariantArrayTyped(void* _arr, int32_t elemEnum) {
    if (_arr) return vb6_VariantArrayCopy(_arr);
    return vb6_VariantArrayBorrowTyped(NULL, elemEnum);
}

/* 账 §11.182 (第一百九十九刀): 上面那枚的**借用兄弟** —— 描述符在时不做深拷 (只按描述符标签), 不在时
   走同一段「空白描述符拿标签」的路。为什么需要它: 九枚只读谓词的实参是按值 `vb6_VARIANT`, 谁也不会
   VariantClear 那个临时量 (§11.106 第一百二十四刀: 对象档因此漏引用), 于是深拷出来的副本会漏。
   真机 P238 (局部/模块级 × Long/Date/String/Byte/Variant/一维/多维):
     未分配 / Erase 之后一律答 8192|元素码 + "<元素>()" + IsArray=True, **Err 恒 0**,
     UBound 才是 9 —— 与 §11.180 给 `v = q` 的那一档同一张表。
   ⚠ 标签仍不自己查表、不新增问 vb6_SaVtOfArrayPtr 的地方 (A17 钉死): 非 NULL 交既有
   vb6_VariantArray, NULL 交栈上空白描述符那一段 (与父函数共用一个落点)。 */
vb6_VARIANT vb6_VariantArrayBorrowTyped(void* _arr, int32_t elemEnum) {
    if (_arr) return vb6_VariantArray(_arr);
    vb6_VARIANT v;
    memset(&v, 0, sizeof(v));
    v.vt = (vb6_vartype)((uint16_t)vb6_vtArray
        | (uint16_t)vb6_SaVtFromElemType((vb6_safearray_elemtype)elemEnum));
    v.parray = vb6_SaUninitPlaceholder();
    return v;
}

// 第404格: `Byte()` 晚绑定实参的装箱口 (见 vb6rtl_variant.h 的声明)。
// 描述符在 → 与 vb6_SafeArray1D* 同一档的标签; 不在 (ReDim 之前 / Erase 之后) →
// 按声明写 vtArray|VT_UI1, 与真机 P238 的空白描述符那一档同形。
vb6_VARIANT vb6_VariantByteArraySlot(void* _arr) {
    return _arr ? vb6_VariantArray(_arr)
                : vb6_VariantArrayBorrowTyped(NULL, vb6_sa_byte);
}

// 账 #305 §B218 (甲) 腿⑤ 数组档 (第一百四十刀): 见 vb6rtl_array.h 的注释。
// 逐元素放手时先把槽清空: 被放手那枚的 Class_Terminate 若回头写这一格
// (`Set holder.mKids(i) = Nothing`), 清过的槽不会被退第二遍。
void vb6_SA_ReleaseElements(void* arrV, unsigned long (*release)(void*)) {
    vb6_SafeArray1D* arr = (vb6_SafeArray1D*)arrV;
    if (!arr || !release || arr->elemType != vb6_sa_ptr || !arr->data) return;
    for (int32_t i = 0; i < arr->count; i++) {
        void** slot = (void**)((char*)arr->data + i * arr->elemSize);
        if (*slot) {
            void* elem = *slot;
            *slot = NULL;
            release(elem);
        }
    }
}

// 账 #305 §B218 (甲) 腿⑤ 第五格 (第一百四十九刀): 上面那位主人的**多维兄弟**。
// 步进口径与 vb6_SafeArrayDestroyND 里 bstr / variant 那两档一字相同 (按 i * elemSize 线性走
// totalElements 格) —— 多维载体的元素在 data 里本就是这个线性布局, 维度只影响下标算术。
// 该调谁的 Release 仍只有调用方知道 (每类一对出口, 裸结构体没有 vtable)。
// 先清槽再放手: 被放手那枚的 Class_Terminate 若回头写这一格, 不会被退第二遍。
void vb6_SA_ReleaseElementsND(void* arrV, unsigned long (*release)(void*)) {
    vb6_SafeArrayND* arr = (vb6_SafeArrayND*)arrV;
    if (!arr || !release || arr->elemType != vb6_sa_ptr || !arr->data) return;
    for (int32_t i = 0; i < arr->totalElements; i++) {
        void** slot = (void**)((char*)arr->data + i * arr->elemSize);
        if (*slot) {
            void* elem = *slot;
            *slot = NULL;
            release(elem);
        }
    }
}

// Fix <vbeclipse> 2026-10-06: Erase 语句的数组变量出口 (VB6 文档口径):
//   · 动态数组 → 释放存储, 变量置 NULL (须 ReDim 才能用);
//   · 固定数组 → **保留存储**, 元素重置: 数值/UDT 置零, BSTR 逐个置零长串,
//     Variant 逐个置 Empty (先清各元素持有的 BSTR, 同 Destroy1D 的既有清理口径)。
// 此前固定数组也走 Destroy1D 被整块释放, 之后再访问 VarArray(i) → 错误 9
// (.temp/errtest/t3.bas 实测: Erase VarArray 后 UBound 直接退 9)。
// UDT 元素只置零不释放内嵌 BSTR/数组 (与 Destroy1D 同一限制), 记为已知偏差。
void vb6_EraseArrayVar(vb6_SafeArray1D** parr) {
    if (!parr) return;
    vb6_SafeArray1D* arr = *parr;
    if (!arr) return;
    /* 动态数组可以声明为 `Dim a() As T` 后再 `ReDim a(x, y)` 升成多维:
       载体在运行期是 vb6_SafeArrayND, 但发码只按声明秩选了本出口。若直接按
       1D 描述符读 isDynamic/data 会把 ND 的 bounds 当指针解引用 (CompositionNodes
       classFrameBuffer.create: Erase pixels_hdr() 撞 AV 写 0x4000)。按 cDims/
       fFeatures 运行期分派到 ND 销毁。 */
    if (arr->cDims > 1 || arr->fFeatures == (uint16_t)VB6_SA_ND_FFEATURES) {
        vb6_SafeArrayDestroyND((vb6_SafeArrayND*)arr);
        *parr = NULL;
        return;
    }
    if (arr->isDynamic) {
        vb6_SafeArrayDestroy1D(arr);
        *parr = NULL;
        return;
    }
    if (arr->data) {
        if (arr->elemType == vb6_sa_bstr) {
            for (int32_t i = 0; i < arr->count; i++) {
                BSTR* slot = (BSTR*)((char*)arr->data + i * arr->elemSize);
                if (*slot) vb6_BSTR_Free(*slot);
            }
        } else if (arr->elemType == vb6_sa_variant) {
            /* 固定 Variant 数组: 每元素置 Empty — vb6_VariantClear 递归释放
               元素持有的 BSTR/嵌套数组后清零 (docs: "Each element set to Empty") */
            for (int32_t i = 0; i < arr->count; i++) {
                vb6_VARIANT* slot = (vb6_VARIANT*)((char*)arr->data + i * arr->elemSize);
                vb6_VariantClear(slot);
            }
        } else if (arr->elemType == vb6_sa_ptr) {
            /* 对象数组: 每元素置 Nothing — Release 后清指针 */
            for (int32_t i = 0; i < arr->count; i++) {
                void** slot = (void**)((char*)arr->data + i * arr->elemSize);
                if (*slot) vb6_ReleaseObject(slot);
            }
        }
        memset(arr->data, 0, (size_t)arr->count * arr->elemSize);
    }
}

// b982: 数组赋值出口的 dst 可能已经是 ND 描述符 (例如 UDT 深拷贝
// ColorTableSTRCUT.Tables() 在 CacheColorTables/RestoreColorTables 间来回赋值).
// vb6_SafeArrayDestroy1D 按 1D 布局读 elemType/data, 对 ND 会把 totalElements
// 当 data 指针 free. 按 fFeatures 标记分派.
static void vb6_SaDestroyAssignDst(vb6_SafeArray1D* dst) {
    if (!dst) return;
    if (vb6_SaNdIsOurs(dst)) vb6_SafeArrayDestroyND((vb6_SafeArrayND*)dst);
    else vb6_SafeArrayDestroy1D(dst);
}

// Fix 170: VB6 整体数组赋值 `A() = B()` —— 返回 src 的**深拷贝**新载体, 并销毁原 dst。
// 不能直接把 src 的指针赋给 dst: 两个名字会指向同一个 vb6_SafeArray1D, 作用域结束时
// 各自 vb6_SafeArrayDestroy1D → double free (且一侧 ReDim 会神秘改变另一侧内容)。
// dst==src 时同样安全 (先建副本再销毁 dst)。
vb6_SafeArray1D* vb6_ArrayAssign1D(vb6_SafeArray1D* dst, vb6_SafeArray1D* src) {
    return vb6_ArrayAssign1D_Cb(dst, src, NULL);
}

/* 真 OLE SAFEARRAY 源的克隆 (ParamArray 形参就是这一形: `SAFEARRAY* of VARIANT`)。
   前端 24 字节与本描述符同布局, 但 offset 24 的 uBound / 28 的 isDynamic 落在
   1 维 SAFEARRAY 之外 (OLE 描述符只有 24 + 8 字节), 读它们是堆上的邻居数据。
   旧实现把这枚垃圾 uBound 抄进**自家**描述符 (fFeatures 换成 0xA1D1), 之后
   `vTemp(0)` 走 vb6_SaElemPtr 的 `idx > uBound` 判定抛错误 9。
   实测 PhotoDemon Plugin_lz4.CallCDeclW: `vTemp = pa` (4 个实参) 之后 vTemp(0)
   在 FormMain 启动、加载左侧工具箱时抛 9 —— 窗口回调里没有 VB 错误处理器, 变成
   0xC000041D (FATAL_USER_CALLBACK_EXCEPTION)。另一台机上堆邻居恰好是大数, 同一句
   侥幸通过 ⇒ 这一格是**随机**红的。
   这里按 OLE 口径重建: 界与元素类型都问 SAFEARRAY API, Variant 元素逐枚
   vb6_VariantCopy (与 C3 自有源同一份所有权口径)。
   不是真 SAFEARRAY (取界失败) 时答 NULL, 由调用方退回旧路径 (手工拼前缀那一档
   —— b691_fake_safearray / PhotoDemon Strings.StrStrBM —— fFeatures=0, 不会进来)。 */
static vb6_SafeArray1D* vb6_ArrayCloneOle1D(vb6_SafeArray1D* dst, const void* srcV) {
    SAFEARRAY* sa = (SAFEARRAY*)srcV;
    LONG lb = 0, ub = -1;
    if (FAILED(SafeArrayGetLBound(sa, 1, &lb))) return NULL;
    if (FAILED(SafeArrayGetUBound(sa, 1, &ub))) return NULL;
    VARTYPE vt = VT_VARIANT;
    if (FAILED(SafeArrayGetVartype(sa, &vt))) vt = VT_VARIANT;
    int32_t count = (ub >= lb) ? (int32_t)(ub - lb + 1) : 0;

    vb6_SafeArray1D* res = (vb6_SafeArray1D*)calloc(1, sizeof(vb6_SafeArray1D));
    if (!res) return NULL;
    vb6_Sa1DInit(res);
    res->isDynamic = 1;
    res->lBound = lb;
    res->count  = count;
    res->uBound = (count > 0) ? (lb + count - 1) : (lb - 1);

    if (vt == VT_BSTR) {
        res->elemType = vb6_sa_bstr;
        res->elemSize = (int32_t)sizeof(BSTR);
        if (count > 0) res->data = calloc((size_t)count, sizeof(BSTR));
        if (res->data) {
            for (int32_t i = 0; i < count; i++) {
                LONG idx = lb + i;
                BSTR b = NULL;
                if (SUCCEEDED(SafeArrayGetElement(sa, &idx, &b)) && b) {
                    ((BSTR*)res->data)[i] = SysAllocString(b);
                    SysFreeString(b);
                }
            }
        }
    } else if (vt == VT_VARIANT) {
        res->elemType = vb6_sa_variant;
        res->elemSize = (int32_t)sizeof(vb6_VARIANT);
        if (count > 0) res->data = calloc((size_t)count, sizeof(vb6_VARIANT));
        if (res->data) {
            for (int32_t i = 0; i < count; i++) {
                LONG idx = lb + i;
                VARIANT tmp;
                VariantInit(&tmp);
                if (SUCCEEDED(SafeArrayGetElement(sa, &idx, &tmp))) {
                    vb6_VariantCopy((vb6_VARIANT*)((char*)res->data + (size_t)i * res->elemSize),
                                    (const vb6_VARIANT*)&tmp);
                    VariantClear(&tmp);
                }
            }
        }
    } else {
        /* 纯值档 (Long/Double/UDT …): 无所有权成员, 按 OLE 元素宽度整块搬。 */
        res->elemType = vb6_sa_empty;
        res->elemSize = (int32_t)SafeArrayGetElemsize(sa);
        if (res->elemSize <= 0) res->elemSize = 1;
        void* raw = NULL;
        if (count > 0 && SUCCEEDED(SafeArrayAccessData(sa, &raw)) && raw) {
            size_t bytes = (size_t)count * (size_t)res->elemSize;
            res->data = malloc(bytes);
            if (res->data) memcpy(res->data, raw, bytes);
            SafeArrayUnaccessData(sa);
        }
    }
    if (!res->data && count > 0) { free(res); return NULL; }
    if (dst && dst != (vb6_SafeArray1D*)srcV) vb6_SafeArrayDestroy1D(dst);
    return res;
}

// Fix 178: 见 vb6rtl_array.h 的注释 —— cb 非空时逐元素深拷贝 (vb6_sa_udt 载体)。
vb6_SafeArray1D* vb6_ArrayAssign1D_Cb(vb6_SafeArray1D* dst, vb6_SafeArray1D* src,
                                      vb6_udt_elem_copy cb) {
    vb6_SafeArray1D* res = NULL;
    // 两个名字已共用同一载体 (Fix 178 之前的旧别名) 时: 克隆一份且**不销毁** dst,
    // 否则 src 侧会跟着悬垂。
    int32_t sameCarrier = (dst != NULL && dst == src);
    // b982: ND (多维) 源必须按 vb6_SafeArrayND 布局克隆. 不能掉进下面的 1D
    // 路径: ND 的 offset 12 是 totalElements 而非 data, offset 4 是 elemType
    // 而非 elemSize —— 会把 totalElements (例: 257=0x101) 当源指针作 memcpy,
    // 点 Grayscale Cheetah -> CacheColorTables 深拷贝 UDT 时 0xC0000005.
    if (src && vb6_SaNdIsOurs(src)) {
        const vb6_SafeArrayND* snd = (const vb6_SafeArrayND*)src;
        vb6_SafeArrayND* rnd = (vb6_SafeArrayND*)calloc(1, sizeof(vb6_SafeArrayND));
        if (!rnd) return dst;
        rnd->cDims = snd->cDims;
        rnd->fFeatures = (uint16_t)VB6_SA_ND_FFEATURES;
        rnd->elemType = snd->elemType;
        rnd->elemSize = snd->elemSize > 0 ? snd->elemSize : vb6_SaElemSize(snd->elemType);
        rnd->totalElements = snd->totalElements;
        for (int32_t d = 0; d < snd->cDims && d < 16; d++) rnd->bounds[d] = snd->bounds[d];
        if (snd->totalElements > 0 && snd->data && rnd->elemSize > 0) {
            size_t bytes = (size_t)snd->totalElements * (size_t)rnd->elemSize;
            rnd->data = malloc(bytes);
            if (!rnd->data) { free(rnd); return dst; }
            memcpy(rnd->data, snd->data, bytes);
            if (rnd->elemType == vb6_sa_bstr) {
                for (int32_t i = 0; i < rnd->totalElements; i++) {
                    BSTR* slot = (BSTR*)((char*)rnd->data + (size_t)i * rnd->elemSize);
                    if (*slot) *slot = SysAllocString(*slot);
                }
            } else if (rnd->elemType == vb6_sa_variant) {
                for (int32_t i = 0; i < rnd->totalElements; i++) {
                    vb6_VARIANT* d = (vb6_VARIANT*)((char*)rnd->data + (size_t)i * rnd->elemSize);
                    vb6_VARIANT* s = (vb6_VARIANT*)((char*)snd->data + (size_t)i * snd->elemSize);
                    memset(d, 0, sizeof(vb6_VARIANT));
                    vb6_VariantCopy(d, s);
                }
            } else if (cb) {
                for (int32_t i = 0; i < rnd->totalElements; i++) {
                    void* d = (char*)rnd->data + (size_t)i * rnd->elemSize;
                    const void* s = (const char*)snd->data + (size_t)i * snd->elemSize;
                    cb(d, s);
                }
            }
        }
        if (dst && !sameCarrier) vb6_SaDestroyAssignDst(dst);
        return (vb6_SafeArray1D*)rnd;
    }
    if (src) {
        /* 真 OLE SAFEARRAY 源: 标记既不是 C3 1D 两档, 也不是 ND 自有标记。
           fFeatures=0 的是「手工拼前缀」那一档 (b691), 继续走旧路径。 */
        uint16_t srcFf = (uint16_t)src->fFeatures;
        if (srcFf != 0 && !vb6_SaFfIsOurs(srcFf)
            && srcFf != (uint16_t)VB6_SA_ND_FFEATURES && src->cDims == 1) {
            vb6_SafeArray1D* oleClone = vb6_ArrayCloneOle1D(dst, src);
            if (oleClone) return oleClone;
        }
        res = (vb6_SafeArray1D*)calloc(1, sizeof(vb6_SafeArray1D));
        if (!res) { return dst; }
        vb6_Sa1DInit(res);  /* 与 Create1D/ReDim1D_Udt 同一初始化 */
        res->elemType = src->elemType;
        res->elemSize = src->elemSize;
        res->lBound   = src->lBound;
        res->uBound   = src->uBound;
        res->count    = src->count;
        res->isDynamic = src->isDynamic;
        if (src->count > 0 && src->data && src->elemSize > 0) {
            size_t bytes = (size_t)src->count * (size_t)src->elemSize;
            res->data = malloc(bytes);
            if (!res->data) { free(res); return dst; }
            memcpy(res->data, src->data, bytes);
            // 持有所有权的元素类型: memcpy 后每个槽位仍指向 src 的对象, 需逐个复制
            if (res->elemType == vb6_sa_bstr) {
                for (int32_t i = 0; i < res->count; i++) {
                    BSTR* slot = (BSTR*)((char*)res->data + (size_t)i * res->elemSize);
                    if (*slot) *slot = SysAllocString(*slot);
                }
            } else if (res->elemType == vb6_sa_variant) {
                for (int32_t i = 0; i < res->count; i++) {
                    vb6_VARIANT* d = (vb6_VARIANT*)((char*)res->data + (size_t)i * res->elemSize);
                    vb6_VARIANT* s = (vb6_VARIANT*)((char*)src->data + (size_t)i * src->elemSize);
                    // 裸 memcpy 让 d 与 src 共享 BSTR/对象指针: 必须**清空**(而非 Clear)
                    // 后再 VariantCopy, 否则会把 src 仍持有的对象释放掉。
                    memset(d, 0, sizeof(vb6_VARIANT));
                    vb6_VariantCopy(d, s);
                }
            } else if (cb) {
                // Fix 178: UDT 元素 —— 槽位刚被 memcpy 成 src 元素的位拷贝, 交给
                // 生成的 vb6_udtcpy_<T> 逐成员建立新副本 (String/子数组/Variant)。
                for (int32_t i = 0; i < res->count; i++) {
                    void* d = (char*)res->data + (size_t)i * res->elemSize;
                    const void* s = (const char*)src->data + (size_t)i * src->elemSize;
                    cb(d, s);
                }
            }
        }
    }
    if (dst && !sameCarrier) vb6_SaDestroyAssignDst(dst);
    return res;
}

void* vb6_SafeArrayGetPtr(vb6_SafeArray1D* arr, int32_t index) {
    /* 上界与 vb6_SaElemPtr / vb6_UBound 同一口径: 手工拼前缀 / 真 OLE SAFEARRAY
       没有 offset 24 的 uBound 槽, 读它是堆邻居 (见 vb6_UBound 尾部注释)。 */
    if (!arr || index < arr->lBound || index > vb6_Sa1DUpperBound(arr)) return NULL;
    return (char*)arr->data + (index - arr->lBound) * arr->elemSize;
}

void vb6_SafeArrayPutElem(vb6_SafeArray1D* arr, int32_t index, void* value) {
    if (!arr || index < arr->lBound || index > vb6_Sa1DUpperBound(arr)) return;
    void* dest = (char*)arr->data + (index - arr->lBound) * arr->elemSize;
    // BSTR: 先释放旧值, 再赋新值
    if (arr->elemType == vb6_sa_bstr) {
        BSTR* slot = (BSTR*)dest;
        if (*slot) vb6_BSTR_Free(*slot);
        BSTR newVal = *(BSTR*)value;
        *slot = newVal;
    } else {
        memcpy(dest, value, (size_t)arr->elemSize);
    }
}

// 账 §11.183（第二百刀）: UBound/LBound 的**维号**与载体同一套口径 —— 真机 P239 读数:
//   未分配 / `Erase` 之后、维号 <1、维号 > 维数, 一律 9 "Subscript out of range";
//   1D 数组上 dim≠1 同样 9。改前 ND 那两枚对 NULL 与越界维号**直接返 0**,
//   1D 那两枚**无视** dimension (`UBound(b,2)` 交回 uBound)。
// 一处出口: 四处守卫共用（与冷路径 vb6_SaElemFail 同一句文案）。
static void vb6_ArrDimFail(void) {
    vb6_ErrRaise(9, vb6_BSTR_FromStr(L"VBA.Information"),
                 vb6_BSTR_FromStr(L"Subscript out of range"));
}

int32_t vb6_UBound(vb6_SafeArray1D* safeArray, int32_t dimension) {
    // Fix <vbeclipse> rev4 (2026-09-30): 数组状态追踪, 由 C3_SA_TRACE=1 门控。
    // 崩溃现场 `[edx+ecx*4]` 里 edx(=arr->data)是 NULL 而 uBound>=0 —— 只有把
    // cDims/fFeatures/elemType/elemSize/lBound/uBound/count/data 全打出来才能判是
    // "结构本身是垃圾"还是"结构对但 data 没分配"。纯 ASCII 输出 (窄流+C locale)。
    if (getenv("C3_SA_TRACE")) {
        fprintf(stderr, "[SA] UBound arr=%p cDims=%u ff=0x%X et=%d es=%d lb=%d ub=%d cnt=%d data=%p\n",
                (void*)safeArray,
                safeArray ? (unsigned)safeArray->cDims : 0u,
                safeArray ? (unsigned)safeArray->fFeatures : 0u,
                safeArray ? (int)safeArray->elemType : -1,
                safeArray ? (int)safeArray->elemSize : -1,
                safeArray ? (int)safeArray->lBound : -999,
                safeArray ? (int)safeArray->uBound : -999,
                safeArray ? (int)safeArray->count : -999,
                safeArray ? safeArray->data : NULL);
        fflush(stderr);
    }
    // Fix <vbeclipse> rev2 (2026-09-29, 用户在真 VB6 里实测确认):
    // `UBound(<未分配的动态数组>)` 在 VB6 是**运行时错误 9 (下标越界)**,
    // 不是返回某个数。工程正是靠 `On Error GoTo ErrorHandle` 接住它实现
    // "空表"语义 (List.cls: Contains=False / Count=-1 都写在错误处理器里)。
    // 本函数此前两个版本都是**猜的**:
    //   v1: return 0  → `For i = 0 To UBound(x)` 跑一次, VB6_SA_AT 读 NULL+0xc
    //                    → 0xC0000005 (实测 List.cls Contains);
    //   v2: return -1 → 常见 For 循环零迭代, 看似没事, 但**没有 On Error 的
    //                    调用点被静默放过** —— 真 VB6 会报错, 这里却吞掉。
    // 现按 VB6 语义抛 9: 有 On Error 的过程 longjmp 到它的处理器 (与 VB6 一致),
    // 没有的走 vb6_ErrRaise 的未处理路径 (报错退出, 也与 VB6 编译版一致)。
    if (vb6_SaIsUninit(safeArray)) {
        vb6_ErrRaise(9, vb6_BSTR_FromStr(L"VBA.Information"),
                     vb6_BSTR_FromStr(L"Subscript out of range"));
        return -1;  /* 不可达: vb6_ErrRaise 必 longjmp 或 ExitProcess */
    }
    // 1D 描述符判定: cDims==1 且 fFeatures 是本 RTL 的标记 (见 vb6rtl_array.h)。
    // ND 描述符首 WORD 是 cDims (2..16) —— 两者不会混。
    if (vb6_SaIs1D(safeArray)) {
        // Confirmed 1D array
        if (dimension != 1) { vb6_ArrDimFail(); return -1; }   /* §11.183: P239 N5 ub2/lb2/ub0 = 9 */
        return safeArray->uBound;
    }
    // Not a 1D array - try ND path
    if (dimension > 1) {
        return vb6_UBoundND((vb6_SafeArrayND*)safeArray, dimension);
    }
    // Fallback: check if it looks like an ND array (C3 自有 / 外部 OLE 布局都认)
    uint16_t possibleDimCount = *(const uint16_t*)safeArray;
    if (possibleDimCount >= 2 && possibleDimCount <= 16) {
        vb6_SafeArrayND* ndArr = (vb6_SafeArrayND*)safeArray;
        if ((vb6_SaNdIsOurs(ndArr) && ndArr->totalElements > 0 && ndArr->data != NULL)
            || vb6_SaNdIsOle(ndArr)) {
            return vb6_UBoundND(ndArr, dimension);
        }
    }
    /* 外来 1D 描述符 (手工拼前缀 / 真 OLE SAFEARRAY): offset 24 的 uBound 根本不存在,
       读它是堆邻居。PhotoDemon Strings.CountCharOccurrences 用
       `VBHacks.WrapArrayAroundPtr_Int` 把 String 顶成 Integer 数组再
       `For i = 0 To UBound(srcAsShorts)` —— 旧实现答垃圾: 邻居是负数时循环零圈(侥幸),
       是正数时一直走到 cnt 那一格才被 vb6_SaElemPtr 拦下 ⇒ 错误 9 (冒烟 48000793767
       在 FormMain_UpdateMainLayout → Toolboxes.CalculateNewToolboxRects 里红)。
       与 vb6_SaElemPtr / vb6_Sa1DUpperBound 同一口径: lBound + cElements - 1。
       只管 1D; 2..16 维 (含未分配的自有 ND) 维持原来的出口。 */
    if (possibleDimCount == 1) return vb6_Sa1DUpperBound(safeArray);
    return safeArray->uBound;
}

int32_t vb6_LBound(vb6_SafeArray1D* safeArray, int32_t dimension) {
    // 与 vb6_UBound 同族: 未分配的动态数组在 VB6 里 LBound 也是错误 9
    // (不是返回 0) —— 见 vb6_UBound rev2 的说明。
    if (vb6_SaIsUninit(safeArray)) {
        vb6_ErrRaise(9, vb6_BSTR_FromStr(L"VBA.Information"),
                     vb6_BSTR_FromStr(L"Subscript out of range"));
        return 0;  /* 不可达 */
    }
    // 1D 描述符判定: 与 vb6_UBound 同一口径 (见 vb6rtl_array.h)。
    if (vb6_SaIs1D(safeArray)) {
        if (dimension != 1) { vb6_ArrDimFail(); return -1; }   /* §11.183: 与 UBound 同 */
        return safeArray->lBound;
    }
    if (dimension > 1) {
        return vb6_LBoundND((vb6_SafeArrayND*)safeArray, dimension);
    }
    uint16_t possibleDimCount = *(const uint16_t*)safeArray;
    if (possibleDimCount >= 2 && possibleDimCount <= 16) {
        vb6_SafeArrayND* ndArr = (vb6_SafeArrayND*)safeArray;
        if ((vb6_SaNdIsOurs(ndArr) && ndArr->totalElements > 0 && ndArr->data != NULL)
            || vb6_SaNdIsOle(ndArr)) {
            return vb6_LBoundND(ndArr, dimension);
        }
    }
    return safeArray->lBound;
}

// 越界读数 (C3_SA_TRACE)。刻意抽成独立函数: 下面两条冷路径必须保持"函数头到
// vb6_ErrRaise(9 的距离很短"的形状 —— `scripts/check_sa_access.ps1` 的 A3/A6
// 是在固定窗口里匹配 `vb6_ErrRaise(\s*9` 来钉"冷路径真的抛 9"的, 探针内联进来
// 会把窗口撑爆 (实测 A3 变红)。
static void vb6_SaElemTrace(void* arr, int32_t idx) {
    if (!getenv("C3_SA_TRACE")) return;   // 与 vb6_UBound rev4 同一个开关
    vb6_SafeArray1D* a = (vb6_SafeArray1D*)arr;
    fprintf(stderr, "[SA] elem access out of range: arr=%p idx=%d lb=%d ub=%d\n",
            (void*)a, (int)idx,
            a ? (int)a->lBound : -999, a ? (int)vb6_Sa1DUpperBound(a) : -999);
    if (a) {
        /* 外来描述符没有 offset 28 的 isDynamic 扩展槽, 读它等于读隔壁内存 ⇒ 只在本 RTL
           自己的描述符上打真值, 外来档标 -1。 */
        fprintf(stderr, "[SA]   desc: cDims=%u ff=0x%X elemType=%d elemSize=%d n=%d dyn=%d\n",
                (unsigned)a->cDims, (unsigned)a->fFeatures, (int)a->elemType, (int)a->elemSize,
                (int)a->count, vb6_SaFfIsOurs(a->fFeatures) ? (int)a->isDynamic : -1);
        if (a->data) {
            const unsigned char* p = (const unsigned char*)a->data;
            fprintf(stderr, "[SA]   slots:");
            for (int k = 0; k < 4; k++)
                fprintf(stderr, " %p", *(const void**)(const void*)(p + (size_t)k * 4));
            fprintf(stderr, "\n");
        }
    }
    fflush(stderr);
}

// 账 #209: VB6_SA_AT 的冷路径 —— 未分配的动态数组或下标越界。口径与上面
// vb6_UBound/vb6_LBound 的 rev2 完全一致 (用户在真 VB6 实测: 都是错误 9,
// 有 On Error 走处理器, 没有就报错退出), 这里只多带一条越界读数便于定位。
void vb6_SaElemFail(void* arr, int32_t idx) {
    vb6_SaElemTrace(arr, idx);
    vb6_ErrRaise(9, vb6_BSTR_FromStr(L"VBA.Information"),
                 vb6_BSTR_FromStr(L"Subscript out of range"));
    exit(9);  /* 不可达: vb6_ErrRaise 必 longjmp 或 ExitProcess */
}

// 多维越界读数 (C3_SA_TRACE)。同样抽成独立函数以保住 A6 的匹配窗口 (见上面 vb6_SaElemTrace)。
static void vb6_SaNdElemTrace(void* arr, const int32_t* idx, int32_t rank) {
    if (!getenv("C3_SA_TRACE")) return;  // 与 vb6_UBound rev4 / vb6_SaElemFail 同一个开关
    vb6_SafeArrayND* a = (vb6_SafeArrayND*)arr;
    fprintf(stderr, "[SA] ND elem access out of range: arr=%p rank=%d dims=%d%s",
            (void*)a, (int)rank, a ? (int)a->cDims : -999,
            (a && !vb6_SaNdIsOurs(a)) ? " (OLE)" : "");
    for (int32_t d = 0; a && d < rank && d < 16; d++) {
        int32_t lb = 0, cnt = 0;
        if (vb6_SaNdIsOurs(a)) {
            lb = a->bounds[d].lBound;
            cnt = a->bounds[d].cElements;
        } else if (d < (int32_t)a->cDims) {
            const vb6_OleSafeArrayHdr* ole = (const vb6_OleSafeArrayHdr*)arr;
            lb = ole->rgsabound[a->cDims - 1 - d].lBound;
            cnt = (int32_t)ole->rgsabound[a->cDims - 1 - d].cElements;
        }
        fprintf(stderr, " d%d=%d[lb=%d n=%d]", (int)d, (int)idx[d], (int)lb, (int)cnt);
    }
    fprintf(stderr, "\n");
    fflush(stderr);
}

// 账 #209 同族: 多维那一支的冷路径。口径与上面那条一模一样 (VB6 的越界就是错误 9),
// 只是把秩数与逐维下标带出来 —— 多维最容易犯的错是"某一维抄错上下界", 光一个 idx 说不清。
void vb6_SaNdElemFail(void* arr, const int32_t* idx, int32_t rank) {
    vb6_SaNdElemTrace(arr, idx, rank);
    vb6_ErrRaise(9, vb6_BSTR_FromStr(L"VBA.Information"),
                 vb6_BSTR_FromStr(L"Subscript out of range"));
    exit(9);  /* 不可达 */
}

// ============================================================
// SAFEARRAY ND - VB6 多维数组实现
// ============================================================

vb6_SafeArrayND* vb6_SafeArrayCreateND(vb6_safearray_elemtype elemType,
    int32_t dimCount, vb6_SafeArrayBound bounds[]) {
    if (dimCount <= 0 || dimCount > 16) return NULL;

    vb6_SafeArrayND* arr = (vb6_SafeArrayND*)calloc(1, sizeof(vb6_SafeArrayND));
    if (!arr) return NULL;

    arr->cDims = (uint16_t)dimCount;
    arr->fFeatures = (uint16_t)VB6_SA_ND_FFEATURES;
    arr->elemType = elemType;
    arr->elemSize = vb6_SaElemSize(elemType);

    int32_t total = 1;
    for (int32_t d = 0; d < dimCount; d++) {
        arr->bounds[d] = bounds[d];
        if (bounds[d].cElements <= 0) {
            arr->totalElements = 0;
            arr->data = NULL;
            return arr;
        }
        total *= bounds[d].cElements;
    }
    arr->totalElements = total;

    if (total > 0) {
        arr->data = calloc((size_t)total, (size_t)arr->elemSize);
        if (!arr->data) {
            free(arr);
            return NULL;
        }
    }

    return arr;
}

void vb6_SafeArrayDestroyND(vb6_SafeArrayND* arr) {
    if (!arr) return;

    if (arr->elemType == vb6_sa_bstr && arr->data) {
        for (int32_t i = 0; i < arr->totalElements; i++) {
            BSTR* slot = (BSTR*)((char*)arr->data + i * arr->elemSize);
            if (*slot) vb6_BSTR_Free(*slot);
        }
    }
    if (arr->elemType == vb6_sa_variant && arr->data) {
        for (int32_t i = 0; i < arr->totalElements; i++) {
            vb6_VARIANT* slot = (vb6_VARIANT*)((char*)arr->data + i * arr->elemSize);
            if (slot->vt == vb6_vtBSTR && slot->bstrVal) {
                vb6_BSTR_Free(slot->bstrVal);
            }
        }
    }

    if (arr->data) free(arr->data);
    free(arr);
}

int32_t vb6_SafeArrayND_Offset(vb6_SafeArrayND* arr, int32_t dimCount, int32_t indices[]) {
    int32_t offset = indices[0] - arr->bounds[0].lBound;
    int32_t stride = arr->bounds[0].cElements;
    for (int32_t d = 1; d < dimCount; d++) {
        offset += (indices[d] - arr->bounds[d].lBound) * stride;
        stride *= arr->bounds[d].cElements;
    }
    return offset;
}

void* vb6_SafeArrayND_GetPtr(vb6_SafeArrayND* arr, ...) {
    if (!arr) return NULL;
    int32_t indices[16];
    va_list ap;
    va_start(ap, arr);
    for (int32_t d = 0; d < arr->cDims; d++) {
        indices[d] = va_arg(ap, int32_t);
    }
    va_end(ap);

    int32_t offset = vb6_SafeArrayND_Offset(arr, arr->cDims, indices);
    if (offset < 0 || offset >= arr->totalElements) return NULL;
    return (char*)arr->data + offset * arr->elemSize;
}

vb6_SafeArrayND* vb6_SafeArrayReDimND(vb6_safearray_elemtype elemType,
    int32_t dimCount, vb6_SafeArrayBound bounds[]) {
    return vb6_SafeArrayCreateND(elemType, dimCount, bounds);
}

vb6_SafeArrayND* vb6_SafeArrayReDimND_Udt(int32_t elemSize,
    int32_t dimCount, vb6_SafeArrayBound bounds[]) {
    if (dimCount <= 0 || dimCount > 16) return NULL;

    vb6_SafeArrayND* arr = (vb6_SafeArrayND*)calloc(1, sizeof(vb6_SafeArrayND));
    if (!arr) return NULL;

    arr->cDims = (uint16_t)dimCount;
    arr->fFeatures = (uint16_t)VB6_SA_ND_FFEATURES;
    arr->elemType = vb6_sa_udt;
    arr->elemSize = elemSize;

    int32_t total = 1;
    for (int32_t d = 0; d < dimCount; d++) {
        arr->bounds[d] = bounds[d];
        if (bounds[d].cElements <= 0) {
            arr->totalElements = 0;
            arr->data = NULL;
            return arr;
        }
        total *= bounds[d].cElements;
    }
    arr->totalElements = total;

    if (total > 0) {
        arr->data = calloc((size_t)total, (size_t)arr->elemSize);
        if (!arr->data) {
            free(arr);
            return NULL;
        }
    }

    return arr;
}

/* 账 #305 §B155 格④ (第四十三刀): 收 elemType —— 「一枚多维描述符按哪一档分配」这个
   决定从此与一维那条 (_T) 同源, 也由调用方 (发码侧知道声明档) 给答案, 运行时不猜。
   三条出口都与一维同形: udt 档这里答不了 → 回落 variant; arr 为空 → 按调用方给的档建;
   档与描述符自己身上的不符 (旧编译器按 empty 分配过) → 数据不可保留, 按正确的重建。 */
/* 账 #305 §B158 (第四十五刀): 多维数组「第几格」这一件事只许一套算术。
   权威就是访问侧那一枚 (vb6_SaNdElemPtr 与 vb6_SafeArrayND_Offset 同一写法)：
       off = Σ (idx[d] - lb[d]) * stride[d],  stride[0] = 1, stride[d] = stride[d-1] * cnt[d-1]
   —— **第 0 维变化最快**。下面两枚 Preserve(多维) 以前各自另写了一份
   stride[d] = stride[d+1] * cnt[d+1] (最后一维最快) 的搬运算术，于是「增长一格」
   把块里除第一列以外的元素全搬到别的格：2×3 长成 2×6 的实测读数见
   .build/b1403_k44probe/{rpn4,rpb4}.txt（修后一台、修前一台）。
   这里收成一枚 static 出口 + 两个消费点，枚举顺序也一起改成同样的「第 0 维最快」。 */
static int32_t vb6_SaNdSlot(const vb6_SafeArrayBound* bounds, int32_t rank,
                            const int32_t* ordinal) {
    int32_t off = 0;
    int32_t stride = 1;
    for (int32_t d = 0; d < rank; d++) {
        off += ordinal[d] * stride;
        stride *= bounds[d].cElements;
    }
    return off;
}

// 账 #305 §B218 (甲) 腿⑤ 第六格 (第一百五十四刀): 多维那一发的**收缩丢尾**也吃同一位主人。
// 为什么这一枚必须是本体、老名字 vb6_SafeArrayReDimPreserveND 只是它的转调:
//   丢的是哪些格、每格多宽, 全由载体自己身上的 bounds / elemSize 在这一发里答 —— 那套格位
//   算术只许有一份 (§B158 那一刀立的口径), 分两枚函数各写一遍就是它的复发。
// release 为空 / 元素档不是 vb6_sa_ptr / 载体还没建 ⇒ 一个字不做 = 老行为逐字节留着。
vb6_SafeArrayND* vb6_SafeArrayReDimPreserveND_Tr(vb6_safearray_elemtype elemType,
    vb6_SafeArrayND* arr, int32_t dimCount, vb6_SafeArrayBound newBounds[],
    unsigned long (*release)(void*)) {
    if (elemType == vb6_sa_udt) elemType = vb6_sa_variant;
    if (!arr) return vb6_SafeArrayReDimND(elemType, dimCount, newBounds);
    if (arr->elemType != vb6_sa_udt && arr->elemType != elemType) {
        vb6_SafeArrayDestroyND(arr);
        return vb6_SafeArrayReDimND(elemType, dimCount, newBounds);
    }

    int32_t newTotal = 1;
    for (int32_t d = 0; d < dimCount; d++) {
        if (newBounds[d].cElements <= 0) {
            vb6_SafeArrayDestroyND(arr);
            return NULL;
        }
        newTotal *= newBounds[d].cElements;
    }

    void* newData = calloc((size_t)newTotal, (size_t)arr->elemSize);
    if (!newData) return arr;

    if (arr->data && arr->totalElements > 0) {
        int32_t minDims = (dimCount < (int32_t)arr->cDims) ? dimCount : (int32_t)arr->cDims;

        int32_t copyCounts[16];
        int32_t oldCounts[16];
        int32_t newCounts[16];

        for (int32_t d = 0; d < dimCount; d++)
            newCounts[d] = newBounds[d].cElements;
        for (int32_t d = 0; d < minDims; d++)
            oldCounts[d] = arr->bounds[d].cElements;
        for (int32_t d = minDims; d < 16; d++)
            oldCounts[d] = 0;

        for (int32_t d = 0; d < dimCount; d++)
            copyCounts[d] = (oldCounts[d] < newCounts[d]) ? oldCounts[d] : newCounts[d];

        int32_t iterMax = 1;
        for (int32_t d = 0; d < minDims; d++)
            iterMax *= copyCounts[d];

        /* 账 #305 §B158: 枚举顺序与格位算术一起改成「第 0 维最快」—— 与访问侧
           vb6_SaNdSlot / vb6_SaNdElemPtr 同一套。秩数变化时高位维取 0 (与改前同语义)。 */
        for (int32_t linear = 0; linear < iterMax; linear++) {
            int32_t idx[16];
            for (int32_t z = 0; z < 16; z++) idx[z] = 0;
            int32_t tmp = linear;
            int32_t bounds_check = 1;
            for (int32_t d = 0; d < minDims; d++) {
                idx[d] = tmp % copyCounts[d];
                tmp /= copyCounts[d];
                if (idx[d] >= oldCounts[d] || idx[d] >= newCounts[d]) {
                    bounds_check = 0;
                    break;
                }
            }
            if (bounds_check) {
                int32_t oldOff = vb6_SaNdSlot(arr->bounds, minDims, idx);
                int32_t newOff = vb6_SaNdSlot(newBounds, dimCount, idx);
                memcpy((char*)newData + newOff * arr->elemSize,
                       (char*)arr->data + oldOff * arr->elemSize,
                       (size_t)arr->elemSize);
            }
        }
    }

    // P1-12修复: BSTR/VARIANT - 旧区域中被丢弃的元素需要释放
    // 账 #305 §B218 (甲) 腿⑤ 第六格: 同一趟循环再认指针档 —— 工程类实例是裸结构体指针,
    // RTL 认不出该调谁的 Release, 所以那一枚 _Release 由发码方递进来 (与一维那位兄弟同口径)。
    if (arr->data && (arr->elemType == vb6_sa_bstr || arr->elemType == vb6_sa_variant
                      || (arr->elemType == vb6_sa_ptr && release))) {
        for (int32_t linear = 0; linear < arr->totalElements; linear++) {
            int32_t tmp = linear;
            int32_t indices[16];
            int32_t d;
            for (d = 0; d < (int32_t)arr->cDims; d++) {   /* 账 #305 §B158: 与访问侧同序 */
                indices[d] = tmp % arr->bounds[d].cElements;
                tmp /= arr->bounds[d].cElements;
            }
            int32_t inNewBounds = 1;
            for (d = 0; d < (int32_t)arr->cDims && d < dimCount; d++) {
                if (indices[d] >= newBounds[d].cElements) { inNewBounds = 0; break; }
            }
            if ((int32_t)arr->cDims > dimCount) inNewBounds = 0;
            if (!inNewBounds) {
                if (arr->elemType == vb6_sa_bstr) {
                    BSTR* slot = (BSTR*)((char*)arr->data + linear * arr->elemSize);
                    if (*slot) vb6_BSTR_Free(*slot);
                } else if (arr->elemType == vb6_sa_variant) {
                    vb6_VARIANT* slot = (vb6_VARIANT*)((char*)arr->data + linear * arr->elemSize);
                    vb6_VariantClear(slot);
                } else if (arr->elemType == vb6_sa_ptr && release) {
                    void** slot = (void**)((char*)arr->data + linear * arr->elemSize);
                    if (*slot) {
                        void* elem = *slot;
                        *slot = NULL;   // 先清槽再放手: 那一枚的 Class_Terminate 回头写这格也不退第二遍
                        release(elem);
                    }
                }
            }
        }
    }

    if (arr->data) free(arr->data);
    arr->data = newData;
    arr->cDims = (uint16_t)dimCount;
    arr->totalElements = newTotal;
    for (int32_t d = 0; d < dimCount; d++)
        arr->bounds[d] = newBounds[d];
    for (int32_t d = dimCount; d < 16; d++) {
        arr->bounds[d].lBound = 0;
        arr->bounds[d].cElements = 0;
    }

    return arr;
}

// 不带回调的那一枚 = 上面本体的转调 (认不出元素类的多维数组继续吃这一发, 产物逐字节不变)。
vb6_SafeArrayND* vb6_SafeArrayReDimPreserveND(vb6_safearray_elemtype elemType,
    vb6_SafeArrayND* arr, int32_t dimCount, vb6_SafeArrayBound newBounds[]) {
    return vb6_SafeArrayReDimPreserveND_Tr(elemType, arr, dimCount, newBounds, NULL);
}

// UDT版ReDim Preserve(多维): 元素尺寸由调用方提供 (sizeof(UDT))。
// NULL 初值不再回落 vb6_sa_empty(4字节), 避免 UDT 多维数组写入越界。
vb6_SafeArrayND* vb6_SafeArrayReDimPreserveND_Udt(int32_t elemSize,
    vb6_SafeArrayND* arr, int32_t dimCount, vb6_SafeArrayBound newBounds[]) {
    if (!arr) return vb6_SafeArrayReDimND_Udt(elemSize, dimCount, newBounds);

    if (arr->elemSize != elemSize) {
        vb6_SafeArrayDestroyND(arr);
        return vb6_SafeArrayReDimND_Udt(elemSize, dimCount, newBounds);
    }

    int32_t newTotal = 1;
    for (int32_t d = 0; d < dimCount; d++) {
        if (newBounds[d].cElements <= 0) {
            vb6_SafeArrayDestroyND(arr);
            return NULL;
        }
        newTotal *= newBounds[d].cElements;
    }

    void* newData = calloc((size_t)newTotal, (size_t)elemSize);
    if (!newData) return arr;

    if (arr->data && arr->totalElements > 0) {
        int32_t minDims = (dimCount < (int32_t)arr->cDims) ? dimCount : (int32_t)arr->cDims;

        int32_t copyCounts[16];
        int32_t oldCounts[16];
        int32_t newCounts[16];

        for (int32_t d = 0; d < dimCount; d++)
            newCounts[d] = newBounds[d].cElements;
        for (int32_t d = 0; d < minDims; d++)
            oldCounts[d] = arr->bounds[d].cElements;
        for (int32_t d = minDims; d < 16; d++)
            oldCounts[d] = 0;

        for (int32_t d = 0; d < dimCount; d++)
            copyCounts[d] = (oldCounts[d] < newCounts[d]) ? oldCounts[d] : newCounts[d];

        int32_t iterMax = 1;
        for (int32_t d = 0; d < minDims; d++)
            iterMax *= copyCounts[d];

        /* 账 #305 §B158: 枚举顺序与格位算术一起改成「第 0 维最快」—— 与访问侧
           vb6_SaNdSlot / vb6_SaNdElemPtr 同一套。秩数变化时高位维取 0 (与改前同语义)。 */
        for (int32_t linear = 0; linear < iterMax; linear++) {
            int32_t idx[16];
            for (int32_t z = 0; z < 16; z++) idx[z] = 0;
            int32_t tmp = linear;
            int32_t bounds_check = 1;
            for (int32_t d = 0; d < minDims; d++) {
                idx[d] = tmp % copyCounts[d];
                tmp /= copyCounts[d];
                if (idx[d] >= oldCounts[d] || idx[d] >= newCounts[d]) {
                    bounds_check = 0;
                    break;
                }
            }
            if (bounds_check) {
                int32_t oldOff = vb6_SaNdSlot(arr->bounds, minDims, idx);
                int32_t newOff = vb6_SaNdSlot(newBounds, dimCount, idx);
                memcpy((char*)newData + newOff * elemSize,
                       (char*)arr->data + oldOff * elemSize,
                       (size_t)elemSize);
            }
        }
    }

    if (arr->data) free(arr->data);
    arr->data = newData;
    arr->cDims = (uint16_t)dimCount;
    arr->elemSize = elemSize;
    arr->totalElements = newTotal;
    for (int32_t d = 0; d < dimCount; d++)
        arr->bounds[d] = newBounds[d];
    for (int32_t d = dimCount; d < 16; d++) {
        arr->bounds[d].lBound = 0;
        arr->bounds[d].cElements = 0;
    }

    return arr;
}

int32_t vb6_UBoundND(vb6_SafeArrayND* arr, int32_t dimension) {
    /* 账 §11.183（第二百刀）: 真机 P239 —— 未分配 / Erase 之后的多维数组 UBound/LBound 是 9,
       不是 0；维号 <1 或 > 维数 也是 9（N1/N3/N4）。LBN。 */
    if (!arr) { vb6_ArrDimFail(); return -1; }
    /* 1D 描述符误入 ND 入口: 发码侧 scanNDArraysInExpr 按**名字**预扫整段过程，
       同一过程里出现过 `UBound(b,2)` 就连 `UBound(b)` 也发 ND 版（P239 N5 的实物）。
       这里按它自己的秩答: dim 必须 1，否则与真机同样 9。 */
    if (vb6_SaIs1D((const void*)arr)) {
        if (dimension != 1) { vb6_ArrDimFail(); return -1; }
        return vb6_Sa1DUpperBound((const vb6_SafeArray1D*)(const void*)arr);
    }
    if (!vb6_SaNdIsOurs(arr)) {
        /* 外部 OLE 布局: 第 dimension 个 VB 下标 (1-based) 的界在 rgsabound[dims-dimension]。 */
        const vb6_OleSafeArrayHdr* ole = (const vb6_OleSafeArrayHdr*)arr;
        int32_t dims = (int32_t)ole->cDims;
        if (dims < 2 || dims > 16 || dimension < 1 || dimension > dims) { vb6_ArrDimFail(); return -1; }
        return ole->rgsabound[dims - dimension].lBound
             + (int32_t)ole->rgsabound[dims - dimension].cElements - 1;
    }
    if (dimension < 1 || dimension > (int32_t)arr->cDims) { vb6_ArrDimFail(); return -1; }
    return arr->bounds[dimension - 1].lBound + arr->bounds[dimension - 1].cElements - 1;
}

int32_t vb6_LBoundND(vb6_SafeArrayND* arr, int32_t dimension) {
    if (!arr) { vb6_ArrDimFail(); return -1; }              /* §11.183: 同 UBoundND */
    if (vb6_SaIs1D((const void*)arr)) {
        if (dimension != 1) { vb6_ArrDimFail(); return -1; }
        return ((const vb6_SafeArray1D*)(const void*)arr)->lBound;
    }
    if (!vb6_SaNdIsOurs(arr)) {
        const vb6_OleSafeArrayHdr* ole = (const vb6_OleSafeArrayHdr*)arr;
        int32_t dims = (int32_t)ole->cDims;
        if (dims < 2 || dims > 16 || dimension < 1 || dimension > dims) { vb6_ArrDimFail(); return -1; }
        return ole->rgsabound[dims - dimension].lBound;
    }
    if (dimension < 1 || dimension > (int32_t)arr->cDims) { vb6_ArrDimFail(); return -1; }
    return arr->bounds[dimension - 1].lBound;
}

// ============================================================
// P3 缺口② (§D 已修复条): `For Each x In <整只 VARIANT 里是 SafeArray>`
//
// VB6 实测 (`.build/vb6base/READINGS.md` P2 表):
//   · Array(1,2,3)        → 3 枚, 元素 VarType=2 (Integer)
//   · Split("a,b,c")      → 元素 VarType=8 (String)
//   · Array() 空数组      → 0 枚, 不报错
//   · 2D Integer 数组     → 线性序 = **第 0 维变化最快** (11,21,12,22,13,23)
// 而 C3 的 ND 描述符 offset 公式 `(i0-lb0)+(i1-lb1)*c0+…` 正好就是"第 0 维最快",
// 所以**按 data 从前往后线性走**即 VB6 顺序, 不必再算下标。
// 元素按数组自身的 elemType 交回一枚 VARIANT (VARIANT 元素交里面的那只)。
// ============================================================
typedef struct vb6_ArrayEnumState {
    void*   tag;        /* 首槽 = &g_vb6_arrayEnumTag (与 Forms 枚举器同一套判别口径) */
    void*   data;       /* 描述符自己的数据区, 不归本状态所有 */
    int32_t index;      /* 0 基线性游标 */
    int32_t count;      /* 1D: count; ND: totalElements */
    int32_t elemSize;
    int32_t elemType;   /* vb6_safearray_elemtype */
} vb6_ArrayEnumState;

static char g_vb6_arrayEnumTag = 0;

static void vb6_SaElemToVariant(int32_t et, const void* p, VARIANT* out) {
    VariantInit(out);
    switch ((vb6_safearray_elemtype)et) {
        case vb6_sa_variant: {
            /* 必须走 RTL 自己的 vb6_VariantCopy, **不能**调 OLEAUT32 的 VariantCopy:
             * 元素里的对象可能是 C3 的伪 IDispatch (工程内 Collection / 类实例),
             * OLEAUT32 会在它的 vtable 上直接 AddRef ⇒ 0xC0000005 (P4 F5 实测
             * faultAddr=C01C01C4 @ OLEAUT32+0x1CF77)。vb6_VariantCopy 用
             * vb6_ComAddRefDispatch 先判可派发再取引用, 与槽位口径一致。 */
            const vb6_VARIANT* src = (const vb6_VARIANT*)p;
            vb6_VariantCopy((vb6_VARIANT*)out, src);
            break;
        }
        case vb6_sa_bstr:
            out->vt = VT_BSTR;
            out->bstrVal = SysAllocString(*(BSTR*)p);
            break;
        case vb6_sa_bool:
            out->vt = VT_BOOL;
            out->boolVal = (*(int16_t*)p) ? VARIANT_TRUE : VARIANT_FALSE;
            break;
        case vb6_sa_byte:  out->vt = VT_UI1; out->bVal = *(uint8_t*)p; break;
        case vb6_sa_int:   out->vt = VT_I2;  out->iVal = *(int16_t*)p; break;
        case vb6_sa_long:  out->vt = VT_I4;  out->lVal = *(int32_t*)p; break;
        case vb6_sa_single:out->vt = VT_R4;  out->fltVal = *(float*)p; break;
        case vb6_sa_double:out->vt = VT_R8;  out->dblVal = *(double*)p; break;
        case vb6_sa_date:  out->vt = VT_DATE; out->dblVal = *(double*)p; break;   /* 账 §11.181 */
        case vb6_sa_currency: out->vt = VT_CY; out->cyVal.int64 = *(int64_t*)p; break;
        case vb6_sa_ptr:
            out->vt = VT_DISPATCH;
            out->pdispVal = *(IDispatch**)p;
            vb6_ComAddRefDispatch(out->pdispVal);   /* 调用方按 VARIANT 协议 Clear, 引用必须自己持一份 */
            break;
        default: break;   /* empty / udt: 交 VT_EMPTY, 不猜 */
    }
}

void* vb6_ForEach_InitVariant(void* vp) {
    extern void* vb6_ForEach_Init(void* disp);
    const vb6_VARIANT* v = (const vb6_VARIANT*)vp;
    if (!v) return NULL;
    if ((v->vt & vb6_vtArray) && v->parray) {
        const void* a = (const void*)v->parray;
        vb6_ArrayEnumState* s = (vb6_ArrayEnumState*)calloc(1, sizeof(vb6_ArrayEnumState));
        if (!s) return NULL;
        s->tag = (void*)&g_vb6_arrayEnumTag;
        if (vb6_SaIs1D(a)) {
            const vb6_SafeArray1D* a1 = (const vb6_SafeArray1D*)a;
            s->data = a1->data;
            s->count = a1->count;
            s->elemSize = a1->elemSize;
            s->elemType = (int32_t)a1->elemType;
        } else {
            const vb6_SafeArrayND* an = (const vb6_SafeArrayND*)a;
            s->data = an->data;
            s->count = an->totalElements;
            s->elemSize = an->elemSize;
            s->elemType = (int32_t)an->elemType;
        }
        return s;
    }
    /* 非阵列档: 与改前 `vb6_ForEach_Init(vb6_VariantToObjectVal(v))` 逐字同义 */
    return vb6_ForEach_Init(vb6_VariantToObjectVal(*v));
}

int vb6_ForEach_IsArrayEnum(void* enumPtr) {
    return enumPtr != NULL && *((void**)enumPtr) == (void*)&g_vb6_arrayEnumTag;
}

int32_t vb6_ForEach_NextArray(void* enumPtr, VARIANT* outVar) {
    vb6_ArrayEnumState* s = (vb6_ArrayEnumState*)enumPtr;
    VariantInit(outVar);
    if (!s || !s->data || s->index >= s->count) return 0;
    const char* p = (const char*)s->data + (ptrdiff_t)s->index * (ptrdiff_t)s->elemSize;
    s->index++;
    vb6_SaElemToVariant(s->elemType, p, outVar);
    return 1;
}

void vb6_ForEach_ReleaseArray(void* enumPtr) {
    free(enumPtr);
}

