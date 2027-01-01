// vb6com_pack.c - vb6com 模块拆分: VARIANT 参数打包/解包
// 由 vb6com.c 按 COM 调用层次拆分而来 (纯搬移, 零行为改动)

#include "vb6com.h"
#include "vb6rtl_base.h"   /* §11.159: vb6_CurrencyScale (定标唯一主人, 与 vb6rtl 族同一份) */
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <math.h>   /* §11.159: 定标已交给 vb6rtl_base.h 的 vb6_CurrencyScale */
#include "vb6com_internal.h"


// ============================================================
// VARIANT 封装 / 解封 (P6.2 cgen使用)
// ============================================================

// 将BSTR封装为VARIANT (返回堆分配的VARIANT*, 需vb6_ComVarClear释放)
void* vb6_ComPackBSTR(const wchar_t* bstr) {
    VARIANT* pv = (VARIANT*)calloc(1, sizeof(VARIANT));
    VariantInit(pv);
    if (bstr) {
        pv->vt = VT_BSTR;
        pv->bstrVal = SysAllocString(bstr);
    } else {
        pv->vt = VT_BSTR;
        pv->bstrVal = NULL;
    }
    return (void*)pv;
}

// 将int32_t封装为VARIANT
void* vb6_ComPackInt(int32_t val) {
    VARIANT* pv = (VARIANT*)calloc(1, sizeof(VARIANT));
    VariantInit(pv);
    pv->vt = VT_I4;
    pv->lVal = val;
    return (void*)pv;
}

// b990: 指针/句柄宽实参 (LongPtr / hWnd / hDC / hInstance) -> VT_I8 (x64) / VT_I4 (x86)。
// 以前 LongPtr 在 kComPackTiers 里没有档, 落默认档 vb6_ComPackInt 被截成低 32 位。
void* vb6_ComPackLongPtr(intptr_t val) {
    VARIANT* pv = (VARIANT*)calloc(1, sizeof(VARIANT));
    VariantInit(pv);
#if defined(_WIN64) || defined(__x86_64__)
    pv->vt = VT_I8;
    pv->llVal = (LONGLONG)val;
#else
    pv->vt = VT_I4;
    pv->lVal = (LONG)val;
#endif
    return (void*)pv;
}

// 将VB6 Boolean (int32_t: -1=True, 0=False) 封装为VARIANT VT_BOOL
// VBScript/COM 期望 VT_BOOL 而非 VT_I4
void* vb6_ComPackBool(int32_t val) {
    VARIANT* pv = (VARIANT*)calloc(1, sizeof(VARIANT));
    VariantInit(pv);
    pv->vt = VT_BOOL;
    pv->boolVal = val ? VARIANT_TRUE : VARIANT_FALSE;
    return (void*)pv;
}

// 将double封装为VARIANT
void* vb6_ComPackDouble(double val) {
    VARIANT* pv = (VARIANT*)calloc(1, sizeof(VARIANT));
    VariantInit(pv);
    pv->vt = VT_R8;
    pv->dblVal = val;
    return (void*)pv;
}

// C30-10 第二十九刀: Currency 实参 -> VT_CY (10000 倍定标整数)。
// VB6 的 Currency 是定点数, 交到 Variant 实参上就是 VT_CY; C3 内部用 double 表示
// (vb6_CCur / vb6_CCurBSTR 都如此), 以前默认档把它当整数截断 —— 实测 CCur(1.5)
// 到对端变成 VT_I4 1。这里按 VB6 精度换回 VT_CY。
// 取整口径只有一位主人: vb6rtl_base.h 的 vb6_CurrencyScale (§11.159) —— 改前这里是
// `llround(val * 10000.0)`, 与 vb6_CCur 一样舍的是**乘积** (两个站各写一遍又各错一次)。
void* vb6_ComPackCur(double val) {
    VARIANT* pv = (VARIANT*)calloc(1, sizeof(VARIANT));
    VariantInit(pv);
    pv->vt = VT_CY;
    pv->cyVal.int64 = (LONGLONG)vb6_CurrencyScale(val);
    return (void*)pv;
}

// C30-10 第二十九刀: Nothing 实参 -> VT_DISPATCH + NULL。
// VB6 的 Nothing 进 Variant 是 VT_DISPATCH (VarType=9), 与 Empty (0) 不是一个东西:
// 实测真组件 `d.Add Nothing` 与 `d.Add Empty` 是两个不同的键。
void* vb6_ComPackNothing(void* ignored) {
    (void)ignored;
    VARIANT* pv = (VARIANT*)calloc(1, sizeof(VARIANT));
    VariantInit(pv);
    pv->vt = VT_DISPATCH;
    pv->pdispVal = NULL;
    return (void*)pv;
}

// 将void*(IDispatch*)封装为VARIANT (用于对象参数)
void* vb6_ComPackObject(void* obj) {
    if (obj && (uintptr_t)obj < 0x10000 && GetEnvironmentVariableA("C3_CRASH_TRACE", NULL, 0) > 0) {
        HMODULE hb = GetModuleHandleA(NULL);
        fprintf(stderr, "[C3_PACK] suspicious obj=%p rva=0x%lx\n", obj,
                (unsigned long)((char*)_ReturnAddress() - (char*)hb)); fflush(stderr);
    }
    VARIANT* pv = (VARIANT*)calloc(1, sizeof(VARIANT));
    VariantInit(pv);
    pv->vt = VT_DISPATCH;
    pv->pdispVal = (IDispatch*)obj;
    if (obj) {
        // czUI fix: RTL 宿主对象 (HWND/UC 实例/集合/字体) 不是真实 COM,
        // 直接 AddRef/Release 会把结构体首字段当 vtable → AV
        // (Charts2020 ClsResizer For-Each Controls 实测)。
        // 宿主对象包一层真实 IDispatch (引用计数 + 晚绑定转发);
        // 真实 COM/ActiveX 对象保持原 AddRef/Release 路径。
        extern int32_t vb6_Host_IsHostObject(void* obj);
        extern void* vb6_UC_WrapHostObject(void* obj);
        if (vb6_Host_IsHostObject(obj)) {
            pv->pdispVal = (IDispatch*)vb6_UC_WrapHostObject(obj);
            pv->vt = VT_DISPATCH;
            /* 第一百二十九刀: 包进来若是一枚内建 Collection, 包装器替它持一份载体引用
               —— 否则 `Set inner = Nothing` 会在宿主那边还拿着包装器时就把载体拆了
               (集合套集合 = Charts 的 ClsResizer 那条路)。只在包装器 free 时放回,
               与 vb6_ComDropPackedOne 的时点无关。 */
            {
                extern int32_t vb6_uc_isColl(const void* p);
                extern void vb6_Collection_AddRef(void* p);
                extern void vb6_UC_WrapHostObjectOwns(void* wrap);
                if (vb6_uc_isColl(obj)) {
                    vb6_Collection_AddRef(obj);
                    vb6_UC_WrapHostObjectOwns((void*)pv->pdispVal);
                }
            }
        } else if (vb6_ComIsDispatchable(obj)) {
            ((IDispatch*)obj)->lpVtbl->AddRef((IDispatch*)obj);
        } else {
            /* 账 #305 第三百四十一刀: 非可分派的垃圾 (BSTR/UDT/野指针) 被当对象
             * 打包 —— 原样 AddRef 会把字符串头当 vtable 调槽 => AV (GUISample
             * AttachPane 链实测 av read 0x2e0032)。不崩优先: 原样装箱 (调用点
             * 反正错了, 空引用比野调用好查), 响亮报出来。 */
            if (GetEnvironmentVariableA("C3_CRASH_TRACE", NULL, 0) > 0) {
                HMODULE hb341 = GetModuleHandleA(NULL);
                fprintf(stderr, "[C3_PACK] not-dispatchable obj=%p rva=0x%lx\n", obj,
                        (unsigned long)((char*)_ReturnAddress() - (char*)hb341));
                fflush(stderr);
            }
        }
    }
    return (void*)pv;
}

// Fix 160-com-byref: ByRef 对象出参封装.
// ppObj 是调用方 void* 变量的地址; 生成的 VARIANT 为 VT_DISPATCH|VT_BYREF,
// 其 ppdispVal 指向调用方变量。IDispatch::Invoke 把新对象指针写回 *ppObj,
// 调用方变量即持有新方法返回的对象 (Chilkat ObjectOf2/ArrayOf2 等出参语义)。
// 注意: 不做 AddRef —— 变量本身已是有效引用, ByRef 仅传递地址。
void* vb6_ComPackObjectRef(void** ppObj) {
    VARIANT* pv = (VARIANT*)calloc(1, sizeof(VARIANT));
    VariantInit(pv);
    pv->vt = VT_DISPATCH | VT_BYREF;
    pv->ppdispVal = (IDispatch**)ppObj;
    return (void*)pv;
}

// 账 #305 §B224 第二半 (第二百三十九刀): 标量实参的**按引用**打包。
// 真 VB6 客户端实测 (`Dim o As Object` + `o.Bump(x)`，x As Long ⇒ Bump: x=11 r=11)：
// 晚绑定对**带型变量**递的是 VT_BYREF|<该型>，服务端的写回直接落在调用方变量上；
// VBScript 的 Variant 实参递 VT_BYREF|VT_VARIANT，被 VB6 服务端判类型不匹配 —— 差别在
// 实参带不带型，所以这一族必须按 C 存储的真实宽度选标签 (Integer/Boolean 都是 2 字节,
// 用 I4 打写回会越界写 4 字节)。指针直接指调用方变量; VARIANT 本身由调用方 epilogue 回收
// (VT_BYREF 档 VariantClear 不释放任何东西)。
void* vb6_ComPackIntRef(int32_t* p) {
    VARIANT* pv = (VARIANT*)calloc(1, sizeof(VARIANT));
    VariantInit(pv);
    pv->vt = VT_BYREF | VT_I4;
    pv->plVal = (LONG*)p;
    return (void*)pv;
}
void* vb6_ComPackIntegerRef(int16_t* p) {
    VARIANT* pv = (VARIANT*)calloc(1, sizeof(VARIANT));
    VariantInit(pv);
    pv->vt = VT_BYREF | VT_I2;
    pv->piVal = (SHORT*)p;
    return (void*)pv;
}
void* vb6_ComPackBoolRef(int16_t* p) {
    VARIANT* pv = (VARIANT*)calloc(1, sizeof(VARIANT));
    VariantInit(pv);
    pv->vt = VT_BYREF | VT_BOOL;
    pv->pboolVal = (VARIANT_BOOL*)p;
    return (void*)pv;
}
void* vb6_ComPackSingleRef(float* p) {
    VARIANT* pv = (VARIANT*)calloc(1, sizeof(VARIANT));
    VariantInit(pv);
    pv->vt = VT_BYREF | VT_R4;
    pv->pfltVal = (FLOAT*)p;
    return (void*)pv;
}
void* vb6_ComPackDoubleRef(double* p) {
    VARIANT* pv = (VARIANT*)calloc(1, sizeof(VARIANT));
    VariantInit(pv);
    pv->vt = VT_BYREF | VT_R8;
    pv->pdblVal = (DOUBLE*)p;
    return (void*)pv;
}

/* 账 #305 §11.146 (第一百六十四刀): 引用形补上 Byte / Currency / Date 三档。
 * 本仓这三型的 C 存储与 oleaut32 那三格同宽同偏移 (uint8_t / int64_t / double)，
 * 指针直接指调用方那枚槽；服务端那两臂 (vb6_VariantBorrowIntoSlot /
 * vb6_ByRefScalarWriteBack) 的同名档必须先就位，否则槽留 Empty。 */
void* vb6_ComPackByteRef(uint8_t* p) {
    VARIANT* pv = (VARIANT*)calloc(1, sizeof(VARIANT));
    VariantInit(pv);
    pv->vt = VT_BYREF | VT_UI1;
    pv->pbVal = (BYTE*)p;
    return (void*)pv;
}
void* vb6_ComPackCurRef(int64_t* p) {
    VARIANT* pv = (VARIANT*)calloc(1, sizeof(VARIANT));
    VariantInit(pv);
    pv->vt = VT_BYREF | VT_CY;
    pv->pcyVal = (CY*)p;
    return (void*)pv;
}
void* vb6_ComPackDateRef(double* p) {
    VARIANT* pv = (VARIANT*)calloc(1, sizeof(VARIANT));
    VariantInit(pv);
    pv->vt = VT_BYREF | VT_DATE;
    pv->pdate = (DATE*)p;
    return (void*)pv;
}

// 账 #305 §11.143 (第一百六十一刀): 第六档 Ref —— ByRef String。
// 上面五档只认数值/布尔，字符串那一档改前一律按值打包 (vb6_ComPackBSTR)，于是被调方
// 体里 `x = x & "-ok"` 写在**我们自己**那枚副本上，调用方变量原样不动
// (.temp/k162/p1 实测 `Dim s As String: s="hi": o.BumpS s` ⇒ 仍是 "hi"，真 VB6 是 "hi-ok")。
// 这里按晚绑定口径递 VT_BYREF|VT_BSTR，pbstrVal 直指调用方那枚 BSTR 槽；服务端
// (vb6_VariantBorrowIntoSlot / vb6_ByRefScalarWriteBack 的 VT_BSTR 臂) 先自己拷一份、
// 出站再把所有权交回这一格 —— 双方都不许就地清楚调用方那枚串。
// 注意跟 vb6_ComPackObjectRef 的分界：对象那一格递的是 void**，这一格是 BSTR*。
void* vb6_ComPackBSTRRef(BSTR* p) {
    VARIANT* pv = (VARIANT*)calloc(1, sizeof(VARIANT));
    VariantInit(pv);
    pv->vt = VT_BYREF | VT_BSTR;
    pv->pbstrVal = p;
    return (void*)pv;
}

/* 富贵竹 FIX-011/012 (账 #610 第341刀): Variant 出参按引用打包 —— 五档标量 Ref 族
 * 缺的第六档。调用方槽是 vb6_VARIANT, 与 Windows VARIANT 同布局
 * (vb6rtl_variant.h rev11), pvarVal 直接指它。FIX-012 闭环: 递出前先调
 * vb6_VariantComSlotToRealArray 把槽里上一次调用留下的 C3 一维描述符换回
 * 真 SAFEARRAY —— 服务端覆写出参前 VariantClear(槽) 是按 oleaut32 自家布局
 * 行事的, 描述符递出去 = SafeArrayDestroy(垃圾) + double 数据区被当 BSTR
 * 指针逐个 SysFreeString (描述符 fFeatures 的 FADF_BSTR 位是置起的)。 */
void* vb6_ComPackVariantRef(void* pVar) {
    VARIANT* pv;
    vb6_VariantComSlotToRealArray(pVar);
    pv = (VARIANT*)calloc(1, sizeof(VARIANT));
    if (!pv) return NULL;
    VariantInit(pv);
    pv->vt = VT_BYREF | VT_VARIANT;
    pv->pvarVal = (VARIANT*)pVar;
    return (void*)pv;
}

// Fix 104: 将"省略的实参"封装为 VARIANT (VT_ERROR + DISP_E_PARAMNOTFOUND).
// VB6 对 IDispatch 调用省略实参时 (obj.Method a, , c) 传的正是该值, 接收方据此
// 把"未提供"与"显式传 0/空串"区分开. 直接丢弃省略实参会让后续实参前移 (参数错位).
void* vb6_ComPackMissing(void) {
    VARIANT* pv = (VARIANT*)calloc(1, sizeof(VARIANT));
    if (!pv) return NULL;
    VariantInit(pv);
    pv->vt = VT_ERROR;
    pv->scode = DISP_E_PARAMNOTFOUND;   /* 0x80020004 */
    return (void*)pv;
}

// 从VARIANT*解封BSTR (返回BSTR, 调用方需vb6_BSTR_Free释放)
wchar_t* vb6_ComUnpackBSTR(void* variant) {
    if (!variant) return NULL;
    VARIANT* pv = (VARIANT*)variant;
    if (pv->vt == VT_BSTR) {
        if (pv->bstrVal) {
            // 复制BSTR内容, 调用方用vb6_BSTR_Free释放
            return SysAllocString(pv->bstrVal);
        } else {
            // VT_BSTR + bstrVal=NULL = 空BSTR, 返回NULL (与VB6 vb6_BSTR_Empty()一致)
            return NULL;
        }
    }
    /* 第三百七十四刀: 对象读成串 —— VB6 的 StdFont 默认成员就是 Name。真机 `.temp/probe_three`：
       `s = Label1.Font` 答 "MS Sans Serif"（err 0），`Select Case Label1.Font` 的 `Case "MS Sans Serif"`
       也命中。字体代理的**首字段就是 BSTR Name**（见 vb6_ComIface_Font 的定义），所以这里按它答。
       其余伪对象没有默认成员可问，仍交 NULL（不崩、不报错）。 */
    if (pv->vt == VT_DISPATCH || pv->vt == VT_UNKNOWN) {
        void* o374 = (pv->vt == VT_DISPATCH) ? (void*)pv->pdispVal : (void*)pv->punkVal;
        extern int32_t vb6_UC_IsFont(const void*);
        if (o374 && vb6_UC_IsFont(o374)) {
            const wchar_t* nm374 = *(const wchar_t* const*)o374;   /* 首字段 BSTR Name */
            return nm374 ? SysAllocString(nm374) : NULL;
        }
        return NULL;
    }
    // 尝试变体转换
    if (pv->vt != VT_EMPTY && pv->vt != VT_NULL) {
        VARIANT vBstr;
        VariantInit(&vBstr);
        if (SUCCEEDED(vb6_ComChangeType(&vBstr, pv, VT_BSTR))) {
            BSTR tmp = SysAllocString(vBstr.bstrVal);
            VariantClear(&vBstr);
            return tmp;
        }
    }
    return NULL;
}

// 从VARIANT*解封int32_t
int32_t vb6_ComUnpackInt(void* variant) {
    if (!variant) return 0;
    VARIANT* pv = (VARIANT*)variant;
    if (pv->vt == VT_I4) return pv->lVal;
    if (pv->vt == VT_I2) return (int32_t)pv->iVal;
    if (pv->vt == VT_BOOL) return (pv->boolVal == VARIANT_TRUE) ? -1 : 0;
    if (pv->vt == VT_UI1) return (int32_t)pv->bVal;
    /* ai/032 §6.6: 无符号/64 位两档 —— C 截断语义 (与 RTL 取数表同口径)。
     * 不给这几档时落下面的 VariantChangeType(VT_I4): UI4 大值触发 DISP_E_OVERFLOW
     * 被吞成 0 (实测路径: 无符号属性读进 Long)。 */
    /* ai/032 §6.9: 本文件的 pv 是**真 Windows VARIANT***, 所以走它自己的成员名
       (cVal = CHAR 那一个字节 / uiVal = USHORT 那一短字), 不是本仓 vb6_VARIANT 的
       sbVal/usVal —— 那两个只存在于 vb6rtl_variant.h 里, 在这儿写会编不过。 */
    if (pv->vt == VT_I1)  return (int32_t)pv->cVal;    /* ai/032 §6.9 */
    if (pv->vt == VT_UI2) return (int32_t)pv->uiVal;   /* ai/032 §6.9 */
    if (pv->vt == VT_UI4) return (int32_t)pv->lVal;
    if (pv->vt == VT_I8)  return (int32_t)pv->llVal;
    if (pv->vt == VT_UI8) return (int32_t)pv->llVal;
    /* 第三百七十一刀: 对象当数值读 —— 真机 `x = Label1.Font` 报 13（x 保 0）。
       这里以前落 VariantChangeType(dispatch → I4)：伪对象（字体代理，首字段是 BSTR）
       没有 vtable，换算失败后 vb6_ComVarClear 又按 VT_DISPATCH 释放 ⇒ AV
       （探针 `.temp/p_obj2long`：0xC0000005 @ GetProp 'Font'，AV EXECUTE target=0x66）。 */
    if (pv->vt == VT_DISPATCH || pv->vt == VT_UNKNOWN) {
        extern void vb6_ErrRaiseNumber(int32_t);
        vb6_ErrRaiseNumber(13);
        return 0;
    }
    // 尝试变体转换
    if (pv->vt != VT_EMPTY && pv->vt != VT_NULL) {
        VARIANT vInt;
        VariantInit(&vInt);
        if (SUCCEEDED(VariantChangeType(&vInt, pv, 0, VT_I4))) {
            return vInt.lVal;
        }
    }
    return 0;
}

// 从VARIANT*解封double
double vb6_ComUnpackDouble(void* variant) {
    if (!variant) return 0.0;
    VARIANT* pv = (VARIANT*)variant;
    if (pv->vt == VT_R8) return pv->dblVal;
    if (pv->vt == VT_R4) return (double)pv->fltVal;
    if (pv->vt == VT_I4) return (double)pv->lVal;
    /* ai/032 §6.6: 无符号/64 位档同格 (VariantChangeType 对 UI8 大值也会丢)。 */
    /* 同上: 真 VARIANT 的成员名 (cVal / uiVal), 不是本仓 vb6_VARIANT 的 sbVal/usVal。 */
    if (pv->vt == VT_I1)  return (double)pv->cVal;    /* ai/032 §6.9 */
    if (pv->vt == VT_UI2) return (double)pv->uiVal;   /* ai/032 §6.9 */
    if (pv->vt == VT_UI4) return (double)pv->ulVal;
    if (pv->vt == VT_I8)  return (double)pv->llVal;
    if (pv->vt == VT_UI8) return (double)pv->ullVal;
    /* 第三百七十一刀: 同 vb6_ComUnpackInt —— 对象读成 Double 也是 13（真机量到 d2=0, err=13）。 */
    if (pv->vt == VT_DISPATCH || pv->vt == VT_UNKNOWN) {
        extern void vb6_ErrRaiseNumber(int32_t);
        vb6_ErrRaiseNumber(13);
        return 0.0;
    }
    // 尝试变体转换
    if (pv->vt != VT_EMPTY && pv->vt != VT_NULL) {
        VARIANT vDbl;
        VariantInit(&vDbl);
        if (SUCCEEDED(VariantChangeType(&vDbl, pv, 0, VT_R8))) {
            return vDbl.dblVal;
        }
    }
    return 0.0;
}

// 从VARIANT*解封对象(void*/IDispatch*)
void* vb6_ComUnpackObject(void* variant) {
    if (!variant) return NULL;
    VARIANT* pv = (VARIANT*)variant;
    if (pv->vt == VT_DISPATCH) {
        // czUI fix: Pack 侧对 RTL 宿主对象 (字体/集合/UC 实例) 包了一层
        // IDispatch 包装器; 解包时必须还原原始对象 — 生成的 ctl 代码对字体
        // 等伪对象按结构体字段直接访问 (vb6_ComIface_Font*), 拿到包装器会
        // 全部失效 (Charts2020 图表标题/百分比文字缺失的根因)
        extern void* vb6_UC_UnwrapHost(void* obj);
        /* 这里**只**做宿主包装器解包: 工程类包装器 (vb6_ComObject) 的还原是
         * 调用点的事 —— 接口视图/`As Object` 那一族必须拿到 IDispatch 才能 QI,
         * 只有「按 vb6_cls_X* 读字段」的调用点才要实例 (见 cgen_control.cpp 的
         * For Each 项目类分支 + vb6_ComObject_UnboxVb6Instance)。
         * 全局还原会打断 k174_vieweach_station_a (sum 303→0)。 */
        return vb6_UC_UnwrapHost((void*)pv->pdispVal);
    }
    if (pv->vt == VT_UNKNOWN) return (void*)pv->punkVal;
    return NULL;
}

// 释放ComCall/ComGetProp返回的VARIANT* (值类型安全: 释清BSTR/数字等)
void vb6_ComVarClear(void* variant) {
    if (!variant) return;
    VARIANT* pv = (VARIANT*)variant;
    /* 第三百七十一刀: 宿主伪对象（字体代理等）装在 VT_DISPATCH/VT_UNKNOWN 里，但首字段是 BSTR,
       既没有 vtable，也不带计数 —— 交给 VariantClear 会按 pdispVal->lpVtbl->Release 跳野地址
       （探针 `.temp/p_obj2long`：AV EXECUTE target=0x66，栈顶就在 GetProp 'Font' 之后）。
       判据用全仓那一份 vb6_ComIsDispatchable，不另立第二份。 */
    if (pv->vt == VT_DISPATCH || pv->vt == VT_UNKNOWN) {
        void* p = (pv->vt == VT_DISPATCH) ? (void*)pv->pdispVal : (void*)pv->punkVal;
        if (p && !vb6_ComIsDispatchable(p)) VariantInit(pv);
    }
    VariantClear(pv);
    free(pv);
}

// 仅释放VARIANT结构体, 不清除内容 (对象所有权转移: pdispVal已被取走)
void vb6_ComVarFree(void* variant) {
    if (!variant) return;
    free(variant);  // 不调用VariantClear, 对象引用已转移给调用方
}

/* b975 (AnimatedChart): vb6_ComPackUdt 的反向。
   `oItem = cItems(i)` (oItem As ChartItem, VB6 Public Type 值): Add 时 comPackExpr 把
   (*cItem) 的字节经 vb6_VariantFromUdtBytes → vb6_ComPackVariant 打成 SAFEARRAY(VT_UI1)
   存进 Collection (VariantCopy); Item 交回的是装着同名 SAFEARRAY 的堆 VARIANT*。这里按
   目标 sizeof 把字节拷回结构体 (多于目标截断、少于目标只拷实有字节, 不写越界), 再按
   vb6_ComVarClear 的约定清并 free 那枚堆块。非字节数组档 (Empty/Null 等) 什么都不写, 仅回收。 */
void vb6_ComUnpackUdt(void* dst, int32_t cbDst, void* variant) {
    VARIANT* pv = (VARIANT*)variant;
    if (!pv) return;
    if (dst && cbDst > 0 && (pv->vt == (VT_ARRAY | VT_UI1) || pv->vt == (VT_ARRAY | VT_I1))
        && pv->parray) {
        void* data = NULL;
        if (SUCCEEDED(SafeArrayAccessData(pv->parray, &data)) && data) {
            LONG lb = 0, ub = -1;
            if (SUCCEEDED(SafeArrayGetLBound(pv->parray, 1, &lb))
                && SUCCEEDED(SafeArrayGetUBound(pv->parray, 1, &ub))) {
                LONG n = ub - lb + 1;
                if (n > cbDst) n = cbDst;
                if (n > 0) memcpy(dst, data, (size_t)n);
            }
            SafeArrayUnaccessData(pv->parray);
        }
    }
    vb6_ComVarClear(variant);
}

/* ucTreeView (2026-11-06): `X Is <晚绑定调用结果>` 的身份出口。
 * vb6_ComCall / vb6_ComCallByDispid 交回的是**堆上 VARIANT*** (VT_DISPATCH),
 * 里面装的是 vb6_ComObject 包装器; 而 `Is` 的另一侧是裸实例指针。两档地址直接
 * `==` 恒假 (实测 Node.cls 单选段 4 条判断全 eq=0)。
 * 这里做三件事, 顺序不可换:
 *   ① vb6_ComUnpackObject: 宿主包装器 (字体/集合/UC 实例) 还原成宿主对象;
 *   ② vb6_ComObject_UnboxVb6Instance: 工程类包装器还原成裸实例 (非包装器原样交回);
 *   ③ 收回调用结果那枚堆块 (VariantClear 放掉它持有的那一个引用, 集合仍持有自己那份)。
 * 用函数而不用宏: 三条的顺序与"只做一次"必须由 RTL 钉住。 */
void* vb6_ComResultIdentity(void* variant) {
    extern void* vb6_ComObject_UnboxVb6Instance(void* v);
    void* obj;
    if (!variant) return NULL;
    obj = vb6_ComUnpackObject(variant);
    obj = vb6_ComObject_UnboxVb6Instance(obj);
    vb6_ComVarClear(variant);
    return obj;
}

/* 已拆封的 object 视图 (vb6_ComCallObject / vb6_ComGetObjectProp 的结果) 只差
 * "工程类包装器 → 裸实例"这一步; 堆块与引用由调用点自己管, 这里不收回。 */
void* vb6_ComObjectUnbox(void* obj) {
    extern void* vb6_ComObject_UnboxVb6Instance(void* v);
    return vb6_ComObject_UnboxVb6Instance(obj);
}
