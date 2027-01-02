// vb6rtl_com.c - VB6 运行时库: COM 家族：IEnumVARIANT 枚举 + COM 结果转换 + Variant 数组 + LoadPicture/SavePicture/LoadForm
// 2026-09-17 从 src/rtl/core/vb6rtl/vb6rtl.c 按家族拆出（纯搬移，逐行未改）:
//   原第 4699~4793 行
//   原第 4955~5327 行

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
#include <wincodec.h>   /* Fix <vbeclipse> 2026-10-06: WIC — WebP/SVG 等扩展解码 */
#endif

// P24-08: MessageBoxW (user32) + GetConsoleWindow (kernel32)
#pragma comment(lib, "user32.lib")
#pragma comment(lib, "kernel32.lib")

// ============================================================
// P20-02: IEnumVARIANT support for COM For Each
// ============================================================

void* vb6_ComNewEnum(void* disp) {
    if (!disp) return NULL;
    IDispatch* pDisp = (IDispatch*)disp;

    // _NewEnum has DISPID = -4 (DISPID_NEWENUM)
    DISPID dispidNewEnum = -4;
    OLECHAR* wszNewEnum = L"_NewEnum";
    HRESULT hr = pDisp->lpVtbl->GetIDsOfNames(pDisp, &IID_NULL, &wszNewEnum, 1,
                                                LOCALE_USER_DEFAULT, &dispidNewEnum);
    if (FAILED(hr)) {
        // Try known DISPID directly
        dispidNewEnum = -4;
    }

    DISPPARAMS dp = {0};
    VARIANT result;
    VariantInit(&result);
    EXCEPINFO exInfo = {0};

    hr = pDisp->lpVtbl->Invoke(pDisp, dispidNewEnum, &IID_NULL, LOCALE_USER_DEFAULT,
                                DISPATCH_PROPERTYGET | DISPATCH_METHOD,
                                &dp, &result, &exInfo, NULL);
    if (FAILED(hr)) return NULL;

    // QI for IEnumVARIANT
    IEnumVARIANT* pEnum = NULL;
    if (result.vt == VT_UNKNOWN) {
        hr = result.punkVal->lpVtbl->QueryInterface(result.punkVal, &IID_IEnumVARIANT, (void**)&pEnum);
        result.punkVal->lpVtbl->Release(result.punkVal);
    } else if (result.vt == VT_DISPATCH) {
        hr = result.pdispVal->lpVtbl->QueryInterface(result.pdispVal, &IID_IEnumVARIANT, (void**)&pEnum);
        result.pdispVal->lpVtbl->Release(result.pdispVal);
    } else {
        VariantClear(&result);
        return NULL;
    }
    return (void*)pEnum;
}

int vb6_EnumNext(void* penum, vb6_VARIANT* outElem) {
    if (!penum || !outElem) return 0;
    IEnumVARIANT* pEnum = (IEnumVARIANT*)penum;

    VARIANT varElem;
    VariantInit(&varElem);
    ULONG fetched = 0;
    HRESULT hr = pEnum->lpVtbl->Next(pEnum, 1, &varElem, &fetched);

    if (hr != S_OK || fetched == 0) {
        VariantClear(&varElem);
        return 0;
    }

    // Convert COM VARIANT to vb6_VARIANT
    memset(outElem, 0, sizeof(vb6_VARIANT));
    switch (varElem.vt) {
        case VT_EMPTY:  outElem->vt = vb6_vtEmpty; break;
        case VT_NULL:   outElem->vt = vb6_vtNull; break;
        case VT_I2:     outElem->vt = vb6_vtInteger; outElem->iVal = varElem.iVal; break;
        case VT_I4:     outElem->vt = vb6_vtLong; outElem->lVal = varElem.lVal; break;
        /* ai/032 §6.6: 无符号两档 (缺档时 default 是把数值转 BSTR —— 不是答错而是换型)。 */
        /* ai/032 §6.9: 源是真 VARIANT(cVal/uiVal), 槽是本仓 vb6_VARIANT(sbVal/usVal) —— 两侧成员名不同。 */
        case VT_I1:     outElem->vt = (vb6_vartype)VT_I1;  outElem->sbVal = (int8_t)varElem.cVal; break;
        case VT_UI2:    outElem->vt = (vb6_vartype)VT_UI2; outElem->usVal = varElem.uiVal; break;
        case VT_UI4:    outElem->vt = (vb6_vartype)VT_UI4; outElem->ulVal = varElem.ulVal; break;
        case VT_UI8:    outElem->vt = (vb6_vartype)VT_UI8; outElem->ullVal = varElem.ullVal; break;
        case VT_R4:     outElem->vt = vb6_vtSingle; outElem->fltVal = varElem.fltVal; break;
        case VT_R8:     outElem->vt = vb6_vtDouble; outElem->dblVal = varElem.dblVal; break;
        case VT_BSTR:   outElem->vt = vb6_vtBSTR; outElem->bstrVal = varElem.bstrVal; break;
        case VT_BOOL:   outElem->vt = vb6_vtBoolean; outElem->boolVal = varElem.boolVal ? -1 : 0; VariantClear(&varElem); break;
        case VT_DISPATCH: outElem->vt = vb6_vtDispatch; outElem->pdispVal = varElem.pdispVal; break;
        case VT_DATE:   outElem->vt = vb6_vtDate; outElem->dblVal = varElem.date; VariantClear(&varElem); break;
        default: {
            // Convert to BSTR for unknown types (目的档 BSTR 走唯一出口; 布尔在上面已有自己的 case)
            vb6_ComChangeType(&varElem, &varElem, VT_BSTR);
            if (varElem.vt == VT_BSTR) {
                outElem->vt = vb6_vtBSTR;
                outElem->bstrVal = varElem.bstrVal;
            } else {
                VariantClear(&varElem);
            }
            return 1;
        }
    }
    // Cleanup for types we didn't transfer ownership of
    if (varElem.vt != VT_BSTR && varElem.vt != VT_DISPATCH && varElem.vt != VT_UNKNOWN) {
        VariantClear(&varElem);
    }
    return 1;
}

void vb6_EnumRelease(void* penum) {
    if (!penum) return;
    IEnumVARIANT* pEnum = (IEnumVARIANT*)penum;
    pEnum->lpVtbl->Release(pEnum);
}

// ============================================================
// LoadPicture 相关
// 纪律: LoadPicture 返回的是 **VB6 的 StdPicture 对象** (实现 IPicture + IPictureDisp,
// 即 IDispatch*), 是一个**活着的 COM 对象** —— 不是"Release 掉只剩句柄"的残骸。
// 调用方 (ImageList.ListImages.Add 等) 要拿它 AddRef 后长期持有, 镜像 VB6 里
// ListImage.Picture 会 keep 一份引用的行为。谁 AddRef 谁在不用时 vb6_ReleasePicture。
// ============================================================

// OleInitialize 必须至少成功调过一次, 否则 OleLoadPicturePath 静默失败。
// 0=还没试过 / 1=OleInitialize 成 / 2=退化为 CoInitialize
static int vb6_OleEnsureInit(void) {
    static int oleInited = 0;
    if (oleInited) return oleInited;
    HRESULT hrO = OleInitialize(NULL);
    if (SUCCEEDED(hrO)) {
        oleInited = 1;
    } else {
        CoInitialize(NULL);
        oleInited = 2;
    }
    
    return oleInited;
}

// P21-18: LoadPictureEx — OleLoadPicturePath for all image types (BMP/ICO/EMF/WMF/JPG/GIF/PNG)
// 返回活着的 IPicture* (带一次引用); 失败返回 NULL。用完请 vb6_ReleasePicture。
void* vb6_LoadPictureEx(BSTR pathname) {
    if (!pathname) return NULL;
    int oinit = vb6_OleEnsureInit();
    IPicture* pPicture = NULL;
    HRESULT hr = OleLoadPicturePath(pathname, NULL, 0, 0, &IID_IPicture, (void**)&pPicture);
    if (FAILED(hr) || !pPicture) {
        /* DETERMINISTIC GDI FALLBACK — oleaut32's own picture parser is
         * process-fragile under the C3 runtime (observed: OleLoadPicturePath /
         * OleLoadPicture / StdPicture::IPersistStream all E_FAIL in-app on valid
         * files, then S_OK in a plain exe; even the tiny in-memory BMP case flips
         * between runs). GDI file decode (LoadImageW) has been stable every run.
         * Missing files must still yield NULL (the app's CaricaIcone loop relies on
         * LoadPicture failing to stop at the first absent file), so only attempt
         * the fallback when the file actually exists. */
        DWORD fa = GetFileAttributesW(pathname);
        if (fa != INVALID_FILE_ATTRIBUTES) {
            HBITMAP hBmp = (HBITMAP)LoadImageW(GetModuleHandleW(NULL), pathname,
                                               IMAGE_BITMAP, 0, 0, LR_LOADFROMFILE);
            if (hBmp) {
                PICTDESC pd;
                memset(&pd, 0, sizeof(pd));
                pd.cbSizeofstruct = sizeof(pd);
                pd.picType = PICTYPE_BITMAP;
                pd.bmp.hbitmap = hBmp;
                pd.bmp.hpal = NULL;
                IPicture* pWrap = NULL;
                if (SUCCEEDED(OleCreatePictureIndirect(&pd, &IID_IPicture, TRUE, (void**)&pWrap))) {
                    
                    vb6_PictureRegister(pWrap);
                    return (void*)pWrap;
                }
                /* OleCreatePictureIndirect is crippled too: hand the raw HBITMAP
                 * over instead. vb6_SetControlPicture's registered==0 path stores
                 * it as a plain GDI handle and paints it (STATIC + STM_SETIMAGE).
                 * Only reachable when oleaut32's COM picture layer is dead. */
                
                return (void*)hBmp;
            }
            /* Last resort: same file via an IStream + OleLoadPicture. GDI's
             * LoadImageW only decodes BMP/ICO/CUR, so for an existing file that
             * reached here (e.g. a JPEG/PNG that LoadImageW cannot read) this is
             * the only remaining decode path. */
            IPicture* pAlt = NULL;
            DWORD rd = 0, sizeF = 0;
            HANDLE hf = CreateFileW(pathname, GENERIC_READ, FILE_SHARE_READ, NULL, OPEN_EXISTING, 0, NULL);
            if (hf != INVALID_HANDLE_VALUE) {
                sizeF = GetFileSize(hf, NULL);
                HANDLE hg = GlobalAlloc(GMEM_MOVEABLE, sizeF);
                void* pv = GlobalLock(hg);
                if (pv) { ReadFile(hf, pv, sizeF, &rd, NULL); GlobalUnlock(hg); }
                CloseHandle(hf);
                IStream* st = NULL;
                if (pv && SUCCEEDED(CreateStreamOnHGlobal(hg, TRUE, &st))) {
                    OleLoadPicture(st, (LONG)rd, FALSE, &IID_IPicture, (void**)&pAlt);
                    st->lpVtbl->Release(st);
                } else if (pv) {
                    GlobalFree(hg);
                }
            }
            if (pAlt) pAlt->lpVtbl->Release(pAlt);
        }
        /* VB6 语义: LoadPicture 指到**不存在**的文件要抛运行时错误 53 (File not found),
         * 而不是静默返回 Nothing。3DMenu 的 CaricaIcone 循环正是靠
         *   For i = 0 To 40 : On Error GoTo Err: Set Img(Num,i)=LoadPicture(Nfile) : ... : Next
         * 里"第一个缺帧 ⇒ 抛错 ⇒ 跳 Err ⇒ 退出循环"来定 Totale(Num) 的。
         * 早先这里只 return NULL: 循环跑满 40 次, Totale(Num) 被写成 40 (真实只有 18 帧),
         * Timer_Shift 于是把 22 个空帧喂给 ImgMenu(sel) → Picture 被清空 → AutoRedraw 位图
         * 回到 BackColor → `TrspCol = GetPixel(hdc,0,0)` 读到 0xE0E0E0 而不是图标角上的
         * 透明色 0xFAE4E4 → TransBltNow 的 XOR/AND/XOR 掩码合成只能整片糊掉 ⇒
         * 环顶那枚"中间的图标"消失/被背景色方块盖住。
         * 空 pathname 不抛 (VB6 用 LoadPicture("") 清空 Picture, 合法且无错)。
         * On Error Resume Next 下 vb6_RaiseError 会提前返回 —— CaricaIconeSub/CaricaTitoli/
         * CaricaFondi 那些 Resume Next 站点行为不变。 */
        if (pathname && pathname[0] && GetFileAttributesW(pathname) == INVALID_FILE_ATTRIBUTES) {
            extern void vb6_RaiseError(int32_t errNum, BSTR description);
            vb6_RaiseError(53, vb6_BSTR_FromStr(L"File not found"));
        }
        return NULL;
    }
    
    vb6_PictureRegister(pPicture);
    return (void*)pPicture;
}

// ============================================================
// Picture 双支持注册表 (Fix P-BMP-3D):
//   vb6_LoadPictureEx 返回的是 COM IPicture* (VB6 的 StdPicture), 而设计期/资源
//   图片走的是原始 GDI 句柄 (HBITMAP/HICON)。cgen 对 `.Picture =` 一律发
//   vb6_SetControlPicture(句柄语义), 导致 IPicture* 被当 HBITMAP 用 → 图标画不出。
//   这里维护一张"本管线活 IPicture 对象"的开放寻址哈希表, vb6_SetControlPicture
//   据此安全区分 COM 对象与 GDI 句柄。IPicture* 是用户态指针, 绝不与 GDI
//   句柄 (内核句柄表索引, 值很小) 重叠, 因此无歧义无探测。不主动注销:
//   残留条目顶多把某个解放后的地址误判为 COM(概率可忽略, 且不影响正确性)。
// ============================================================
#define VB6_PICREG_SIZE 4096
static uintptr_t g_vb6_picReg[VB6_PICREG_SIZE];

static uint32_t vb6_picRegHash(uintptr_t p) {
    uintptr_t h = (uintptr_t)(p >> 4);
    h ^= h >> 16;
    h *= 0x9E3779B97F4A7C15ull;
    return (uint32_t)(h & (VB6_PICREG_SIZE - 1));
}

void vb6_PictureRegister(void* picture) {
    if (!picture) return;
    uintptr_t p = (uintptr_t)picture;
    uint32_t i = vb6_picRegHash(p);
    for (uint32_t n = 0; n < VB6_PICREG_SIZE; n++, i = (i + 1) & (VB6_PICREG_SIZE - 1)) {
        if (g_vb6_picReg[i] == p) return;
        if (g_vb6_picReg[i] == 0) { g_vb6_picReg[i] = p; return; }
    }
}

int vb6_PictureIsRegistered(const void* picture) {
    if (!picture) return 0;
    uintptr_t p = (uintptr_t)picture;
    uint32_t i = vb6_picRegHash(p);
    for (uint32_t n = 0; n < VB6_PICREG_SIZE; n++, i = (i + 1) & (VB6_PICREG_SIZE - 1)) {
        if (g_vb6_picReg[i] == p) return 1;
        if (g_vb6_picReg[i] == 0) return 0;
    }
    return 0;
}

// 从活着的 IPicture 里取图形句柄 (不销毁 picture 本身)。
// *kind 出 1=BITMAP 2=METAFILE 3=ICON (IPicture::Type 的 PICTTYPE 取值), 可不传 NULL。
// 注意 IPicture::Handle 在对象存活期才有效, 别把句柄单独存起来脱离 picture。
void* vb6_PictureHandleOf(void* picture, int32_t* kind) {
    if (!picture) return NULL;
    /* picture 既可能是 IPicture* (LoadPicture 产物) 也可能是 IPictureDisp*
     * (控件 .Picture 属性交出的 OleCreatePictureIndirect 包装)。后者的 vtable
     * 是 IDispatch (7 槽), 直接按 IPicture vtable 取槽 3 会误调 GetTypeInfoCount。
     * 统一 QI 到 IPicture 再从真 vtable 取 Handle/Type。 */
    static const GUID local_IID_IPicture =
        {0x7BF80980, 0xBF32, 0x101A, {0x8B, 0xBB, 0x00, 0xAA, 0x00, 0x30, 0x0C, 0xAB}};
    IPicture* p = NULL;
    IUnknown* unk = (IUnknown*)picture;
    if (SUCCEEDED(unk->lpVtbl->QueryInterface(unk, &local_IID_IPicture, (void**)&p)) && p) {
        OLE_HANDLE h = 0;
        HRESULT hr = p->lpVtbl->get_Handle(p, &h);
        if (kind) {
            short t = 0;
            if (p->lpVtbl->get_Type(p, &t) == S_OK) *kind = (int32_t)t;
            else *kind = 1;
        }
        p->lpVtbl->Release(p);
        if (hr != S_OK || !h) return NULL;
        return (void*)(intptr_t)h;
    }
    IPicture* q = (IPicture*)picture;
    OLE_HANDLE h = 0;
    if (q->lpVtbl->get_Handle(q, &h) != S_OK || !h) return NULL;
    if (kind) {
        short t = 0;
        if (q->lpVtbl->get_Type(q, &t) == S_OK) *kind = (int32_t)t;
        else *kind = 1;
    }
    return (void*)(intptr_t)h;
}

// 账 #305 第五百零二刀: Variant 里装 StdPicture (VT_DISPATCH) 被当 Long/句柄读取时
// (例如 vkListBox 的 `SelectObject SrcDC, Item.Icon`) 的窄出口: 只对确实实现
// IID_IPicture 的对象返回 Handle, 其它 IDispatch 一律 NULL (保持 VariantToLong 旧口径 0)。
int vb6_PictureTryHandle(void* picture, void** outHandle) {
    if (outHandle) *outHandle = NULL;
    if (!picture) return 0;
    /* 宿主伪对象 (Collection / 工程类实例等) 不是真 IUnknown，直接拿首槽当
     * lpVtbl->QueryInterface 会跳到宿主伪 vtable 的第 0 槽 → 0xC0000005
     * (b306 K02 `v2 = v` live Collection)。与 vb6_ComGetDefaultValue 同一道门。 */
    extern int32_t vb6_Host_IsHostObject(void* obj);
    extern int32_t vb6_ComIsDispatchable(const void* disp);
    if (vb6_Host_IsHostObject(picture) || !vb6_ComIsDispatchable(picture)) return 0;
    static const GUID local_IID_IPicture502 =
        {0x7BF80980, 0xBF32, 0x101A, {0x8B, 0xBB, 0x00, 0xAA, 0x00, 0x30, 0x0C, 0xAB}};
    IPicture* p = NULL;
    IUnknown* unk = (IUnknown*)picture;
    if (FAILED(unk->lpVtbl->QueryInterface(unk, &local_IID_IPicture502, (void**)&p)) || !p)
        return 0;
    OLE_HANDLE h = 0;
    HRESULT hr = p->lpVtbl->get_Handle(p, &h);
    p->lpVtbl->Release(p);
    if (hr != S_OK) return 0;
    if (outHandle) *outHandle = (void*)(intptr_t)h;
    return 1;
}
void* vb6_PictureHandleIfPicture(void* picture) {
    void* h = NULL;
    return vb6_PictureTryHandle(picture, &h) ? h : NULL;
}
// 释放 LoadPicture 返回的 picture 对象 (Release)。
void vb6_ReleasePicture(void* picture) {
    if (!picture) return;
    ((IPicture*)picture)->lpVtbl->Release((IPicture*)picture);
}

// ============================================================
// COM 调用结果→vb6_VARIANT 转换
// 账 #305 §B142 (第五十三刀): 「这一枚 Windows VARIANT 的数值住在槽的哪一格」以前答了
// **两遍** —— vb6_VariantFromComResult(134 行) 与 vb6_VariantFromStackVARIANT(121 行) 的
// 23 档逐条相同(剥掉注释 diff 只余四处不同)，而那四处全是**所有权**：BSTR(偷 / 复制)、
// DISPATCH(置 NULL 转移 / 受守卫 AddRef)、SAFEARRAY 的 BSTR 元素(偷指针 / 逐个复制)、
// 以及「没列到的那一档交什么」。两枚公开名照旧留给发码(它们是全仓按名字发射的)，
// 差的那一件事改成一枚参数(steal = 消耗所有权，与原 FromComResult 同口径)。
// 一起拍掉的第二件事：数组性以前是一张**八行的名单**，名单外的 VT_ARRAY|VT_DATE 那一类
// 落进 default 的**数组块**(把标量字段当 SAFEARRAY 解 = SafeArrayGetDim(垃圾)，块尾还
// pv->parray = NULL 抹掉原值)，名单外的标量也走同一块；那块底下那格换 BSTR 的兜底
// 因此从来没被任何一枚走到过。现在数组只问 `vt & VT_ARRAY` 这一面旗标，认不出的标量
// 统一走换 BSTR 那一格。
// ============================================================
/* 账 #611 第349刀: 真 OLE **多维** SAFEARRAY → C3 vb6_SafeArrayND 的唯一转换出口。
 * 定义在 vb6_ComSaVtBlittable 之后 (那张白名单在 616 行), 这里先挂原型: 下面
 * vb6_ComVariantIntoSlot 的数组臂要问它, 而它自己逐枚搬 VT_VARIANT 元素时又递归问
 * vb6_ComVariantIntoSlot —— 两枚互相看得见才不用抄第二份搬运逻辑。 */
static void vb6_ComNDArrayIntoSlot(SAFEARRAY* psa, UINT dim, VARTYPE baseVt,
                                   vb6_VARIANT* s);

static vb6_VARIANT vb6_ComVariantIntoSlot(VARIANT* pv, int steal) {
    vb6_VARIANT result;
    memset(&result, 0, sizeof(result));
    if (!pv) { result.vt = vb6_vtEmpty; return result; }
    // Windows VARENUM 与 vb6_vartype 值一致, 可直接赋值
    result.vt = (vb6_vartype)pv->vt;

    if (pv->vt & VT_ARRAY) {
        /* P24-02: VT_ARRAY - 将Windows SAFEARRAY转换为vb6_SafeArray1D。
           元素档问 vb6_SaElemTypeFromVt(唯一那张反向表)、宽度交回 vb6_SaElemSize、标签交回
           vb6_SaVtFromElemType —— 这三张表吃同一个枚举，不在这里第二次答(§B159 第五十刀)。 */
        SAFEARRAY* psa = pv->parray;
        UINT cDims = psa ? SafeArrayGetDim(psa) : 0;
        if (psa && cDims == 1) {
            LONG lBound = 0, uBound = 0;
            SafeArrayGetLBound(psa, 1, &lBound);
            SafeArrayGetUBound(psa, 1, &uBound);
            int32_t count = uBound - lBound + 1;
            VARTYPE baseVt = pv->vt & VT_TYPEMASK;
            vb6_safearray_elemtype et = vb6_SaElemTypeFromVt(baseVt);
            int32_t esz = vb6_SaElemSize(et);

            vb6_SafeArray1D* arr = (vb6_SafeArray1D*)calloc(1, sizeof(vb6_SafeArray1D));
            vb6_Sa1DInit(arr);
            arr->elemType = et;
            arr->elemSize = esz;
            arr->lBound = lBound;
            arr->uBound = uBound;
            arr->count = count;
            arr->data = calloc(count, esz);
            arr->isDynamic = 0;
            // Copy elements from Windows SAFEARRAY
            char* srcData = (char*)psa->pvData;
            if (baseVt == VT_VARIANT) {
                // VARIANT elements: convert each to vb6_VARIANT
                for (int32_t i = 0; i < count; i++) {
                    VARIANT* srcElem = (VARIANT*)(srcData + i * sizeof(VARIANT));
                    vb6_VARIANT* dstElem = (vb6_VARIANT*)((char*)arr->data + i * sizeof(vb6_VARIANT));
                    VARIANT* copy = (VARIANT*)malloc(sizeof(VARIANT));
                    VariantInit(copy);
                    VariantCopy(copy, srcElem);
                    *dstElem = vb6_ComVariantIntoSlot(copy, 1);
                }
            } else if (baseVt == VT_BSTR) {
                BSTR* dstBstr = (BSTR*)arr->data;
                for (int32_t i = 0; i < count; i++) {
                    if (steal) {
                        /* 消耗式: 把指针搬过来并清掉源里那一格，免得外层的 VariantClear 放它 */
                        dstBstr[i] = ((BSTR*)srcData)[i];
                        ((BSTR*)srcData)[i] = NULL;
                    } else {
                        dstBstr[i] = SysAllocString(((BSTR*)srcData)[i]);
                    }
                }
            } else {
                // Numeric types: direct memcpy
                memcpy(arr->data, srcData, (size_t)count * esz);
                /* 账 #305 §B142 (第五十三刀)刻意留的一格，别当成已经修好：认不出档的元素
                   (VT_DATE / VT_CY / VT_I8 / VT_DECIMAL / VT_DISPATCH / VT_UI4 ...)在这里回落
                   variant 档 ⇒ 对端一格 8/4/16 字节、我们一格 sizeof(vb6_VARIANT)，这一条
                   memcpy 就是越界读。第五十三刀先试过「问 SafeArrayGetElemsize 拿对端宽度、
                   不符就逐元素装箱」，实测把语义改坏了(见 emit 后的元素读回 3 + 堆写坏 0xC0000374
                   —— 那张宽度答案与尺寸表打架时，逐元素那一支写的是**槽**而描述符按 4 字节步长
                   分配)。宽度这一问要在动手前先量准(§B165 旁边另记)，不在本刀半修。 */
            }
            result.vt = (vb6_vartype)(vb6_vtArray | vb6_SaVtFromElemType(et));
            result.parray = arr;
        } else if (psa && cDims >= 2 && cDims <= 16) {
            /* 账 #611 第349刀: 改前这一格整个不接 —— 上面那一臂只认 cDims==1,
             * 于是 result 留着 VT_ARRAY|码 的标签却 parray=NULL, 读侧一律 Empty。
             * 多维那一问交给唯一转换出口(下面 vb6_ComNDArrayIntoSlot), 不在这里
             * 抄第二份界/元素搬运。元素档认不出时那枚出口交回 vtEmpty, 与 §B144
             * 「宁可少给, 不猜」同口径。 */
            vb6_ComNDArrayIntoSlot(psa, cDims,
                                   (VARTYPE)(pv->vt & VT_TYPEMASK), &result);
        }
        if (steal) pv->parray = NULL;  /* 只有消耗式才动源里那一格 */
        return result;
    }

    switch (pv->vt) {
        case VT_EMPTY: break;
        case VT_NULL:  break;
        case VT_I2:    result.iVal = pv->iVal; break;
        case VT_I4:    result.lVal = pv->lVal; break;
        case VT_R4:    result.fltVal = pv->fltVal; break;
        case VT_R8:    result.dblVal = pv->dblVal; break;
        case VT_CY:    result.cyVal = *(int64_t*)&pv->cyVal; break;
        case VT_DATE:  result.dblVal = pv->date; break;
        case VT_BSTR:
            if (steal) {
                result.bstrVal = pv->bstrVal;
                pv->bstrVal = NULL;  // 转移所有权, 防止VariantClear释放
            } else {
                result.bstrVal = SysAllocString(pv->bstrVal);  /* copy (不转移所有权) */
            }
            break;
        case VT_DISPATCH:
            result.pdispVal = pv->pdispVal;
            if (steal) {
                pv->pdispVal = NULL;  // 转移所有权
            } else if (pv->pdispVal) {
                // Fix <vbeclipse>: 用受守卫的 vb6_ComAddRefDispatch (内含 vb6_ComIsDispatchable),
                // 与 vb6_VariantObject 同口径。`For Each ctrl In Controls` 交回的是**裸子控件
                // HWND** (宿主分派层的对象表示), 不是真 IDispatch —— 裸 AddRef 会把 HWND 首字段
                // 当 vtable 解引用 → av read (ucTabStrip.UserControl_Resize 实测)。真 COM 接收者
                // 仍照常 AddRef; 析构侧 vb6_ReleaseObject 同判据跳过, 收支平衡。
                vb6_ComAddRefDispatch(pv->pdispVal);
            }
            break;
        case vb6_vtUnknown: /* b965: IUnknown 派生对象 (IStream 等), 与 VT_DISPATCH 同槽 */
            result.pdispVal = pv->punkVal;
            if (steal) {
                pv->punkVal = NULL;
            } else if (pv->punkVal) {
                pv->punkVal->lpVtbl->AddRef(pv->punkVal);
            }
            break;
        case VT_BOOL:   result.boolVal = pv->boolVal; break;
        case VT_UI1:    result.bVal = pv->bVal; break;
        case VT_ERROR:  result.lVal = pv->scode; break;
        /* 账 #305 §B145: 缺这一档时 FromComResult 的 default 走的是**数组**那段(pv->parray
         * 把 llVal 当指针解) —— 不是「答错数」而是直接垃圾；而 VarAdd(VT_I8, VT_I4) 本来
         * 就交回 vt=20 的结果(实测)，所以这一格是 Variant 算术的必经之路。 */
        case VT_I8:    result.llVal = pv->llVal; break;
        /* ai/032 §6.6: 无符号两档与 VT_I8 同条 —— 缺档时 default 那段会把 ullVal
         * 当数组指针解 (与 §B145 那次同形的垃圾读)。原样带值过界。 */
        case VT_I1:    result.sbVal = (int8_t)pv->cVal; break;   /* ai/032 §6.9: 源侧是真 VARIANT */
        case VT_UI2:   result.usVal = pv->uiVal; break;        /* ai/032 §6.9 */
        case VT_UI4:   result.ulVal = pv->ulVal; break;
        case VT_UI8:   result.ullVal = pv->ullVal; break;
        case VT_DECIMAL:
            /* 账 #305 §B144: 这一档只问唯一出口「DECIMAL 住在哪一字节」—— 两架构的布局
             * 不在这里抄第二遍(这里曾经抄过两次，都是抄错的)。 */
            {
                const DECIMAL *d144 = vb6_DecimalPtrFromVariant(pv);
#ifdef _WIN64
                if (d144) memcpy(&result.decVal, d144, sizeof(result.decVal));
#else
                /* 两种所有权都要一份私有副本: x86 那台的 DECIMAL 是对端 VARIANT **内联**那
                   16 字节(§B144)，借用出去的存活期只到调用方清完它那枚 VARIANT 为止。 */
                result.pdecVal = (DECIMAL *)CoTaskMemAlloc(sizeof(DECIMAL));
                if (result.pdecVal && d144)
                    memcpy(result.pdecVal, d144, sizeof(DECIMAL));
#endif
            }
            break;
        default:
            /* 认不出的标量档(原两枚双胞胎都没走到过这里): 交 oleaut32 换算成串，
               换不动就交 Empty —— 与「答错数」相比，这一格交的是一个读得出的答案。 */
            {
                VARIANT vBSTR;
                VariantInit(&vBSTR);
                if (SUCCEEDED(vb6_ComChangeType(&vBSTR, pv, VT_BSTR))) {
                    result.vt = vb6_vtBSTR;
                    result.bstrVal = vBSTR.bstrVal;
                    vBSTR.bstrVal = NULL;
                } else {
                    result.vt = vb6_vtEmpty;
                }
                VariantClear(&vBSTR);
            }
            break;
    }
    return result;
}

// 此函数**消耗** VARIANT* 的所有权, 调用后原指针不可再使用(交给 VariantClear + free)。
// 用法: v = dic.Item("hello") 这类「COM 交回一枚堆上的 VARIANT」的场景。
vb6_VARIANT vb6_VariantFromComResult(void* variant_ptr) {
    VARIANT* pv = (VARIANT*)variant_ptr;
    if (!pv) {
        vb6_VARIANT empty;
        memset(&empty, 0, sizeof(empty));
        empty.vt = vb6_vtEmpty;
        return empty;
    }
    vb6_VARIANT result = vb6_ComVariantIntoSlot(pv, 1);
    { static int slotTrace = -1;
      if (slotTrace < 0) slotTrace = getenv("C3_SLOT_TRACE") ? 1 : 0;
      if (slotTrace) fprintf(stderr, "[SLOT3] into-slot ok vt=%d\n", (int)result.vt); }
    VariantClear(pv);  // 清理原始VARIANT (BSTR/pdispVal 已转移的那几格是 NULL)
    free(pv);
    { static int slotTrace2 = -1;
      if (slotTrace2 < 0) slotTrace2 = getenv("C3_SLOT_TRACE") ? 1 : 0;
      if (slotTrace2) fprintf(stderr, "[SLOT4] free ok vt=%d\n", (int)result.vt); }
    return result;
}

/* 第404格: `dst() = <晚绑定调用>` 的唯一出口。
 * 为什么需要: 调用方拿到的是堆上 `VARIANT*` (`vb6_ComCall` 等原型都是 `void*`),
 * 而整体数组赋值站 (`vb6_ArrayAssign1D`) 的第二形参是 `vb6_SafeArray1D*` ——
 * `void*` 隐式转换把 VARIANT 头当描述符读 (实测 UBound 答 1162694472)。
 * 口径: 先用 §B144 唯一出口吃成槽 (数组档此时是我们的描述符副本, 归本蛋),
 * 数组档 → 深拷贝进 dst (Fix 170; dst 非 NULL 时旧载体由它退掉), 其余档
 * (Empty/Null/非数组) 保持 dst 不动; 最后清槽 (数组那格已摘空, 不双放)。 */
vb6_SafeArray1D* vb6_ArrayAssignFromComResult(vb6_SafeArray1D* dst, void* variant_ptr) {
    vb6_VARIANT src = vb6_VariantFromComResult(variant_ptr);
    vb6_SafeArray1D* res = dst;
    if ((src.vt & vb6_vtArray) && src.parray) {
        res = vb6_ArrayAssign1D(dst, src.parray);
        src.parray = NULL;   /* 副本归 res; 那枚入站描述符留在 src 让 Clear 回收 */
    }
    vb6_VariantClear(&src);
    return res;
}

// 账 #305 第二百四十四刀: 「这发晚绑定调用的结果当 VB6 的真值」—— 三件事一次办完:
//   一是走 vb6_VariantToBool 那一位既有的口径主人按档读回真值 (Empty/0/False 为假);
//   二是消耗参数带来的那一枚堆上 VARIANT —— vb6_VariantFromComResult 的契约就是吃掉所有权
//      (内部 VariantClear + free, 见上面那枚), 这里绝不能再 free 一次;
//   三是收回二深拷出来的那枚槽 (BSTR / 对象 / 数组那几档有载荷, 不收就漏)。
// 从前发码在条件那一读直接 if (vb6_ComCall(...)), 测的是指针, 恒真。
int16_t vb6_ComResultToBool(void* variant_ptr) {
    vb6_VARIANT v = vb6_VariantFromComResult(variant_ptr);
    int16_t r = vb6_VariantToBool(v);
    vb6_VariantClear(&v);
    return r;
}

/* 第三百六十八刀: IIf 的条件形参在 VB6 里是 `Expression As Boolean` —— 按**静态类型**转换,
 * 不是 If/While 那套真假站。真机 (.temp/probe_iifobj, VB6Mini) 量到的表:
 *   IIf(Label1,1,2) / IIf(Label1.Font,1,2) / IIf(Label1.Caption,1,2)  → 错误 13
 *   IIf(Nothing,1,2)                                                  → 错误 91
 *   IIf("123",1,2) / IIf("True",1,2)                                  → 1 (真)
 *   IIf(Null,1,2)                                                     → 2 (假, §11.256)
 *   IIf(5,1,2)                                                        → 1
 * §11.276 那条「对象进真假站 → True + 91/450」只属于 If/While, 两者档不同, 不能共用
 * vb6_VariantToBool。
 *
 * 对象位: 空 → 91, 非空 → 13 (VB6 没有从对象到 Boolean 的隐式转换)。
 * 注意裸控件那一声 (`IIf(Label1,…)`) 在发码里已经是默认属性读 (一支 wchar_t*), 非空 ⇒ 13,
 * 与真机同答; 只是理由不同 (真机是拒绝对象, 这里是拒绝非数值字符串), 读数一致。 */
int16_t vb6_IIfCondObj(void* p) {
    if (!p) {
        vb6_RaiseError(91, SysAllocString(L"Object variable or With block variable not set"));
        return 0;
    }
    /* b941: VB6 对象进 IIf 的 Boolean 条件位：有默认成员的活对象（如 ADODB.Field，
       `IIf(rs.Fields(2), "Function ", "Sub ")`）取默认成员（Field.Value）再定真假，
       不能一律 13；只有无默认成员的活对象才是 Type mismatch。
       vb6_ComGetDefaultValue 对宿主伪对象/非派发者也返 NULL，下面照旧报 13。 */
    void* dv = vb6_ComGetDefaultValue(p);
    if (dv) return vb6_IIfCondVar(dv);
    vb6_RaiseError(13, SysAllocString(L"Type mismatch"));
    return 0;
}

/* 字符串位: "True"/"False" 按文本, 其余按整串数值解析; 解析不了就是 13 (不是静默的 0)。 */
int16_t vb6_IIfCondStr(const wchar_t* s) {
    wchar_t* endp = NULL;
    double d = 0.0;
    if (!s || !s[0]) {
        vb6_RaiseError(13, SysAllocString(L"Type mismatch"));
        return 0;
    }
    if (_wcsicmp(s, L"true") == 0)  return -1;
    if (_wcsicmp(s, L"false") == 0) return 0;
    d = wcstod(s, &endp);
    while (endp && (*endp == L' ' || *endp == L'\t')) endp++;
    if (endp && endp != s && *endp == 0) return d != 0.0 ? -1 : 0;
    vb6_RaiseError(13, SysAllocString(L"Type mismatch"));
    return 0;
}

/* 晚绑定属性读 (堆上 VARIANT) 当 IIf 条件: 按**值的类型**分档, 口径同上表。
 * Font 这一类属性答的是对象 ⇒ 13 (不是一个数字); Caption 一类答 BSTR ⇒ 整串解析。 */
int16_t vb6_IIfCondVar(void* variant_ptr) {
    vb6_VARIANT v = vb6_VariantFromComResult(variant_ptr);
    int16_t r = 0;
    switch ((vb6_vartype)v.vt) {
        case vb6_vtDispatch:
            if (v.pdispVal) vb6_RaiseError(13, SysAllocString(L"Type mismatch"));
            else            vb6_RaiseError(91, SysAllocString(L"Object variable or With block variable not set"));
            break;
        case vb6_vtBSTR: {
            const wchar_t* s = v.bstrVal;
            wchar_t* endp = NULL;
            double d = 0.0;
            if (!s || !s[0]) { vb6_RaiseError(13, SysAllocString(L"Type mismatch")); break; }
            if (_wcsicmp(s, L"true") == 0)  { r = -1; break; }
            if (_wcsicmp(s, L"false") == 0) { r = 0;  break; }
            d = wcstod(s, &endp);
            while (endp && (*endp == L' ' || *endp == L'\t')) endp++;
            if (endp && endp != s && *endp == 0) r = d != 0.0 ? -1 : 0;
            else vb6_RaiseError(13, SysAllocString(L"Type mismatch"));
            break; }
        case vb6_vtNull:   /* §11.256 P283: Null 当假 */
        case vb6_vtEmpty:
            r = 0;
            break;
        default:
            r = vb6_VariantToBool(v);
            break;
    }
    vb6_VariantClear(&v);
    return r;
}

// 账 #305 第二百四十七刀: 晚绑定调用的结果当 `Not` 的操作数用 —— 与上面同一族, 一次办完
//   「解引用 + 收回那枚堆块 + 按 VB 的档取值」。从前发码把指针本身截成 int32 再取反
//   (`~(int32_t)(vb6_ComCall(...))`) = 恒非零: `If Not <缺席键>` 答对纯属巧合, 而
//   `If Not <在场的键>` 与 `x = Not <在场的键>` 全答反 (真语料按产物 46 处 / 20 份文件)。
// 口径 (本机走 cscript 的 VBScript 引擎量的, 同语言代理): `Not True` = False / `Not False` = True /
//   `Not 5` = -6 / `Not Empty` = -1 / `Not "abc"` = 错误 13。布尔在 -1/0 这套编码下
//   **按位取反与逻辑取反是同一件事**, 所以真值位 (if 非零即真) 与值位 (交回 -1/0/按位值)
//   共用这一枚出口就够。数值档的读法走唯一主人 vb6_VariantToLong (VT_BOOL 归成 -1/0 也在那张表里);
//   它现在对 VT_BSTR 不换算、对浮点按 round —— 那两档与 VB6 的差别是那张表的既有口径, 不在本刀扩。
int32_t vb6_ComResultToNot(void* variant_ptr) {
    vb6_VARIANT v = vb6_VariantFromComResult(variant_ptr);
    int32_t r = (int32_t)(~vb6_VariantToLong(v));
    vb6_VariantClear(&v);
    return r;
}

// P24-03: 栈上 VARIANT → vb6_VARIANT(带权副本, 不动源) —— For Each 那一族用这一枚。
vb6_VARIANT vb6_VariantFromStackVARIANT(VARIANT* pv) {
    return vb6_ComVariantIntoSlot(pv, 0);
}

/* 站点: ParamArray (Windows SAFEARRAY of VT_VARIANT) 当作值参与 Variant 赋值 ——
   ucSegmentedControl 的 mIOleInPlaceActivate OleInvoke 里 `varParam = arrParam`。
   以前 `vb6_VariantFromValue(arrParam)` 的 _Generic 把 SAFEARRAY* 落进 default
   ⇒ vt=VT_DISPATCH / pdispVal=描述符地址 (假对象): IsArray 答 False, 随后
   `UBound(varParam, 1)` 拿到 NULL 描述符 ⇒ 运行期错误 9 (实测启动即崩)。
   这里按 VT_ARRAY|VT_VARIANT 走既有那一趟转换 (vb6_ComVariantIntoSlot, steal=0),
   得到真 vb6_SafeArray1D; 源数组只读、不转移所有权。 */
vb6_VARIANT vb6_VariantFromParamArray(SAFEARRAY* psa) {
    VARIANT v;
    VariantInit(&v);
    if (psa) { v.vt = VT_ARRAY | VT_VARIANT; v.parray = psa; }
    vb6_VARIANT r = vb6_ComVariantIntoSlot(&v, 0);
    v.parray = NULL;   /* IntoSlot 已深拷元素; 清指针格以免后续 clear 动到源数组 */
    return r;
}

/* P4 取证 (2026-11-04, 用户报的 "内存不能 read"): For Each 循环尾清栈上 VARIANT 用的是
 * OLEAUT32 的 VariantClear, 它对 VT_DISPATCH 一律 `pdispVal->lpVtbl->Release`。可 C3 的
 * 伪对象 (内建 Collection = vb6forms 的 vb6_CollRec, 首字段是身份标记 0xC01C01C0,
 * **不是 vtable**) 按全仓既有惯例就存在 VT_DISPATCH 槽里 —— OLEAUT32 把标记当 vtable
 * 去读第 1/2 槽 ⇒ 0xC0000005。实测两处同一枚:
 *   用户截图            instr 774BCF77 (= OLEAUT32+0x1CF77, VariantCopy 读 AddRef) 读 0xC01C01C4
 *   crashprobe(P9/P4)   instr 774BFA5D (= OLEAUT32+0x1FA5D, VariantClear 读 Release) 读 0xC01C01C8
 * 两枚读地址都是 VB6_UC_COLL_TAG(0xC01C01C0) + 槽偏移 ⇒ 是**伪对象被 COM 协议解引用**,
 * 不是引用计数被谁减成 0, 也不是"释放后重用"。
 * 所以这一枚出口只把**对象那一档**换成与 vb6_ReleaseObject 同一判据的释放
 * (真 COM 对象照 Release, 伪对象/句柄跳过), 其余档 (BSTR / 数组 / 数值 / 日期)
 * 原样交回 OLEAUT32 —— 与改前逐字同义。 */
void vb6_VariantClearWin(VARIANT* pv) {
    if (!pv) return;
    if (pv->vt == VT_DISPATCH) {
        vb6_ReleaseObject((void**)&pv->pdispVal);
        pv->vt = VT_EMPTY;
        return;
    }
    VariantClear(pv);
}

/* P24-04: Extract IDispatch pointer from Variant for COM late-binding */
/* When vb6_VARIANT holds an object (vt==vb6_vtDispatch), return its pdispVal; */
/* otherwise return NULL. Used when Variant-typed vars access COM members. */
void* vb6_VariantToObject(vb6_VARIANT* v) {
    if (!v) return NULL;
    if (v->vt == vb6_vtDispatch || v->vt == vb6_vtUnknown) return v->pdispVal;
    return NULL;
}

/* filterList 刀: `槽(下标…)` 的**运行期判档**入口。
   VB6 里这枚槽既可能是数组、也可能是对象 —— `rs("name")` 的 VB6 语义是
   「默认成员带实参调一次 (Fields("name") → Field 对象) → 作为值用再取它的默认属性
   (.Value)」。静态分不出来: filterList 的 `For Each x In f: push t, rs(x)` 里 x 是
   Variant, 装的是 "name" 还是数字要跑起来才知道。旧口径一律发数组读
   (vb6_VariantArrayGet(槽, vb6_VariantToLong(x))) ⇒ "name" 被转成 0、槽里是对象
   ⇒ 抛错误 9, 外层 On Error Resume Next 吞掉 ⇒ 列头有、行数恒为 0。
   判据只看运行期: ① 槽是对象 ⇒ 默认成员调用 + 默认值;
                   ② 否则 ⇒ 既有数组读 (1 枚 Get / 2+ 枚 GetND)。
   发码侧只在**下标档不是数值** (Variant / Unknown) 时走这一枚 —— 数值下标逐字节不动。 */
/* 本 TU 不 include vb6com.h（两模块不互相 include 头），那一支的声明就地 extern。
   **非写不可**：缺原型在 C 里是「隐式 int」，64 位返回值会被截成低 32 位 ——
   后面那句 vb6_VariantFromComResult 拿到一枚截断指针，IntoSlot 读到的 vt 是垃圾，
   default 那一支又把它当数组指针去 ChangeType ⇒ av read 0xC0000005（第350格实测）。 */
extern void* vb6_ComCallDefaultVariant(void* disp, void* args, int32_t argc);
vb6_VARIANT vb6_VariantSlotIndexGet(vb6_VARIANT* v, int32_t argc, void* args_void,
                                    const int32_t* idxs) {
    if (!v) return vb6_VariantEmpty();
    void* obj = vb6_VariantToObject(v);
    if (obj) {
        /* 账 042: 值调用 —— 默认成员常返回标量 (Item/Fields)，
         * 不能借 ComCallObjectDefault 那一档只认对象的出口。 */
        return vb6_VariantFromComResult(
            vb6_ComCallDefaultVariant(obj, args_void, argc));
    }
    if (argc <= 1) return vb6_VariantArrayGet(v, argc == 1 ? idxs[0] : 0);
    /* 多维: GetND 是变参出口, 这里按秩数展开 (VB6 上限 60, 实语料里 2~4 占绝大多数;
       超出 8 维回落一维口径, 不猜)。 */
    switch (argc) {
        case 2: return vb6_VariantArrayGetND(v, 2, idxs[0], idxs[1]);
        case 3: return vb6_VariantArrayGetND(v, 3, idxs[0], idxs[1], idxs[2]);
        case 4: return vb6_VariantArrayGetND(v, 4, idxs[0], idxs[1], idxs[2], idxs[3]);
        case 5: return vb6_VariantArrayGetND(v, 5, idxs[0], idxs[1], idxs[2], idxs[3], idxs[4]);
        case 6: return vb6_VariantArrayGetND(v, 6, idxs[0], idxs[1], idxs[2], idxs[3], idxs[4], idxs[5]);
        case 7: return vb6_VariantArrayGetND(v, 7, idxs[0], idxs[1], idxs[2], idxs[3], idxs[4], idxs[5], idxs[6]);
        case 8: return vb6_VariantArrayGetND(v, 8, idxs[0], idxs[1], idxs[2], idxs[3], idxs[4], idxs[5], idxs[6], idxs[7]);
        default: return vb6_VariantArrayGet(v, idxs[0]);
    }
}

/* 第384格 (VBMAN ActiveX DLL): 上面那枚判档读的**写侧**。
   撞见的形态 (mdTlsNative.bas SplitOrReindex):
       vResult(vTemp(lIdx)) = vTemp(lIdx + 1)
   `vResult` 是 ReDim 出来的 Variant 数组、下标是 Variant 元素 —— 发码侧走运行期判档读
   (vb6_VariantSlotIndexGet)，赋值那一站没人接：生成 `…Get(...) = 值` ⇒ C2106
   「左操作数必须为左值」（ToolsTlsThunks.c:9578/9582 实测）。
   本函数与 Get 同形，末尾多一枚值：槽是数组就走一维/多维的 Set（与 `A(i) = v` 同一条
   元素写语义）；槽是对象时**写不了** —— 默认成员的 Set 需要成员名/dispid，而判档读那一路
   本来就是为了「静态分不出下标还是成员名」才存在的，这里按 VB6 报 438（不静默丢掉）。 */
void vb6_VariantSlotIndexSet(vb6_VARIANT* v, int32_t argc, void* args_void,
                             const int32_t* idxs, vb6_VARIANT val) {
    extern void vb6_RaiseError(int32_t errNum, BSTR description);
    if (!v) return;
    if (vb6_VariantToObject(v)) {
        vb6_RaiseError(438, vb6_BSTR_FromStr(L"Object doesn't support this property or method"));
        return;
    }
    if (argc <= 1) { vb6_VariantArraySet(v, argc == 1 ? idxs[0] : 0, val); return; }
    switch (argc) {
        case 2: vb6_VariantArraySetND(v, 2, idxs[0], idxs[1], val); return;
        case 3: vb6_VariantArraySetND(v, 3, idxs[0], idxs[1], idxs[2], val); return;
        case 4: vb6_VariantArraySetND(v, 4, idxs[0], idxs[1], idxs[2], idxs[3], val); return;
        case 5: vb6_VariantArraySetND(v, 5, idxs[0], idxs[1], idxs[2], idxs[3], idxs[4], val); return;
        case 6: vb6_VariantArraySetND(v, 6, idxs[0], idxs[1], idxs[2], idxs[3], idxs[4], idxs[5], val); return;
        case 7: vb6_VariantArraySetND(v, 7, idxs[0], idxs[1], idxs[2], idxs[3], idxs[4], idxs[5], idxs[6], val); return;
        case 8: vb6_VariantArraySetND(v, 8, idxs[0], idxs[1], idxs[2], idxs[3], idxs[4], idxs[5], idxs[6], idxs[7], val); return;
        default: vb6_VariantArraySet(v, idxs[0], val); return;
    }
}

/* P3 缺口① (§D 已修复条): `Set <对象> = <整只 VARIANT 里是 SafeArray>` —— VB6 实测 424
 * Object required (见 .build/vb6base/READINGS.md P1 表 T2/T4/T9)。
 * 判据只看**运行期** vt 的阵列位, 所以 `Set x = <普通 Variant>` 的既有行为一字不动;
 * 非阵列档原样转调 vb6_VariantToObjectVal (与改前同一个出口)。
 * 与改前唯一的形态差: 调用点名多一个 Checked 后缀。 */
void* vb6_VariantToObjectValChecked(vb6_VARIANT v) {
    extern void vb6_RaiseError(int32_t errNum, BSTR description);
    if (v.vt & vb6_vtArray) {
        vb6_RaiseError(424, vb6_BSTR_FromStr(L"Object required"));
        return NULL;   /* On Error Resume Next 下 vb6_RaiseError 返回, 目标槽保持 NULL */
    }
    return vb6_VariantToObjectVal(v);
}

/* P3 缺口① 的另一半: 目标是 **Variant 槽** 时 VB6 给的是 13 Type mismatch
 * (READINGS.md P1 表 T1/T3/T10/T15/T17 —— 同一个 RHS 换目标类型就换错误号)。
 * 非阵列档原样**浅拷贝** (与改前 `x = value` 同语义); 阵列档报错并交回 Empty
 * (VB6 在 Resume Next 下整条语句被放弃, 槽里仍是原来的 Empty)。 */
vb6_VARIANT vb6_VariantSetCopyChecked(vb6_VARIANT v) {
    extern void vb6_RaiseError(int32_t errNum, BSTR description);
    if (v.vt & vb6_vtArray) {
        vb6_RaiseError(13, vb6_BSTR_FromStr(L"Type mismatch"));
        vb6_VARIANT e;
        VariantInit(&e);
        return e;
    }
    return v;
}

/* P3 缺口③: `Array(...) Is Nothing` —— VB6 实测 **424 Object required**
 * (READINGS.md P3 表 A/E/I/J/K/L), 不是 True。
 * 非阵列档原样转调 vb6_IsNothing(vb6_VariantToObject) (与改前逐字同义)。
 * 报错后交回 1: `On Error Resume Next` 下 VB6 放弃整条语句、既不产生值也不打印,
 * C3 的 Resume Next 是"置 Err 后继续", 交回 1 (= 用户预期的 True) 是两种口径之间
 * 唯一不引入新错值的落点; `On Error GoTo` 走 longjmp, 永远到不了这个返回值。 */
int32_t vb6_VariantIsNothingChecked(vb6_VARIANT* v) {
    extern void vb6_RaiseError(int32_t errNum, BSTR description);
    extern int32_t vb6_IsNothing(void* obj);
    if (!v) return 1;
    if (v->vt & vb6_vtArray) {
        vb6_RaiseError(424, vb6_BSTR_FromStr(L"Object required"));
        return 1;
    }
    return vb6_IsNothing(vb6_VariantToObject(v));
}

/* 账 #305 §B159 (第五十刀): 「这一档元素许不许原样交给对端」。可搬的判据只有一条: 我们那一格的
 * 宽与 SAFEARRAY 对同一个 vt 算出来的宽**逐档相等** —— 于是整块 memcpy 就是正确的编组。
 * bstr / variant 要逐元素深拷贝、udt 的元素尺寸由调用方给、ptr 那一档涉及引用计数:
 * 口径都还没拍 (§B161 记着), 交出去一律答 VT_EMPTY —— 宁可少给, 不猜 (§B144 那条口径)。
 * ⚠ 「这枚数组是哪一档」仍只问 vb6_SaVtFromElemType(vb6rtl_array.c), 这里只补「哪几档许出站」;
 *   VB6 的 VarType 元素码与 Windows 的 VARENUM 同值, 所以那张表的答案可以直接当 vt 用 (第四十六刀注明)。
 */
static VARTYPE vb6_ComSaVtBlittable(vb6_safearray_elemtype et) {
    switch (et) {
        case vb6_sa_bool:
        case vb6_sa_int:
        case vb6_sa_byte:
        case vb6_sa_long:
        case vb6_sa_single:
        case vb6_sa_double:
        case vb6_sa_date:              /* 账 §11.181: DATE 也是 8 字节 POD, 出站答 VT_DATE */
            return (VARTYPE)vb6_SaVtFromElemType(et);
        default:
            return 0;   /* 0 = 这一档不出站 */
    }
}

/* 账 #611 第349刀: 真 OLE **多维** SAFEARRAY → C3 vb6_SafeArrayND 的唯一转换出口。
 * 两条进口都问它: ① vb6_ComVariantIntoSlot 的 COM 结果臂 (FIX-011 读侧);
 *   ② vb6_VariantArrayIntoSlot 的服务端入站臂 (§B162)。口径 = **拷**: 自建描述符、
 *   逐枚搬元素, 源 psa 一个字节都不动 —— 对端那一趟结束会 VariantClear 自己那份。
 *
 * ⚠ 不 cast 结构头, 只走 SafeArray API:
 *   · psa->rgsabound[] 在内存里是**逆序**的 (rgsabound[0] = 最右维), 而 C3
 *     vb6_SafeArrayND.bounds[d] 是正序 d=0..rank-1;
 *   · SAFEARRAYBOUND 是 {cElements, lLbound}, C3 vb6_SafeArrayBound 是
 *     {lBound, cElements} —— 字段序也反了 (账本 L5232 记着这一条)。
 *   本机 .temp/nd349/sa_dim_probe.c 实测 (x64, VT_VARIANT 2D):
 *     SafeArrayCreate(vt,2,rg) 的 rg[d] **正序**对应 SafeArrayGetLBound(psa,d+1);
 *     psa->rgsabound[0] 反而是 rg[1]; 线性 elem(10+i,20+j)=i+2*j ⇒ d=0 最快变化,
 *     与 vb6_SaNdElemPtr 的列主序同序 ⇒ 逐枚线性搬即可, **不重排**。
 *
 * 元素档: VT_VARIANT 逐枚 VariantCopy → vb6_ComVariantIntoSlot(steal=1) 深拷贝
 *   (串/对象/嵌套数组都带权), 不能整块 memcpy; 其余只放行白名单那几档数值档
 *   (宽与 SAFEARRAY 同值 ⇒ memcpy 正确); BSTR / UDT / 认不出的档一律交回 Empty,
 *   与一维那一臂、与出站白名单同一口径, 本刀不扩档。 */
static void vb6_ComNDArrayIntoSlot(SAFEARRAY* psa, UINT dim, VARTYPE baseVt,
                                   vb6_VARIANT* s) {
    vb6_SafeArrayND* nd;
    vb6_SafeArrayBound bounds[16];
    vb6_safearray_elemtype etNd;
    VARTYPE allowNd;
    int32_t eszNd, total, i;
    LONG lo, hi;
    UINT d;
    void* srcData = NULL;
    int isVarNd;

    /* ⚠ 出口刻意是 `void` + 出参, **不返回** vb6_VARIANT: check_builtin_slot_returns.ps1
     * 的 R8 会把「RTL 里声明返回 vb6_VARIANT 的函数」派生成 cgen_variant_slot_prefixes.inc
     * 那张**发码**内置出口表 —— 这枚是纯内部搬运, 后端一次都不会发它的名字, 登记进去就是
     * 「死名躺在表里骗人」(GA 43551067615 首个 compile #2 红项, derived=43 current=42)。
     * 局部变量同样带 Nd 后缀: check_var_arr_inbound.ps1 的 R1/R5 用 Find-Line 全文找
     * **第一次**出现的闸门形状, 且它不剥注释 —— 同名赋值出现在更靠前的位置(连注释里
     * 引一次也算)就会把既有 §B162 那一臂的判据顶到本函数上 (GA 43551067615 的 R1 红项)。 */
    memset(s, 0, sizeof(*s));
    s->vt = vb6_vtEmpty;
    if (!psa || dim < 2 || dim > 16) return;
    isVarNd = (baseVt == VT_VARIANT);
    if (isVarNd) {
        etNd = vb6_sa_variant;
        allowNd = (VARTYPE)VT_VARIANT;
    } else {
        etNd = vb6_SaElemTypeFromVt(baseVt);
        allowNd = vb6_ComSaVtBlittable(etNd);
        if (!allowNd || allowNd != baseVt) return;      /* 白名单外 / 认不出 = 不猜 */
    }
    eszNd = vb6_SaElemSize(etNd);
    if (eszNd <= 0 || (isVarNd && eszNd != (int32_t)sizeof(vb6_VARIANT))) return;
    total = 1;
    for (d = 0; d < dim; d++) {
        if (FAILED(SafeArrayGetLBound(psa, d + 1, &lo)) ||
            FAILED(SafeArrayGetUBound(psa, d + 1, &hi))) return;
        bounds[d].lBound = (int32_t)lo;
        bounds[d].cElements = (int32_t)(hi - lo + 1);
        if (bounds[d].cElements <= 0) return;
        if ((int64_t)total * bounds[d].cElements > 0x7FFFFFFFll) return;
        total *= bounds[d].cElements;
    }
    if (FAILED(SafeArrayAccessData(psa, &srcData)) || !srcData) {
        if (srcData) SafeArrayUnaccessData(psa);
        return;
    }
    nd = vb6_SafeArrayCreateND(etNd, (int32_t)dim, bounds);
    if (!nd || !nd->data) {
        if (nd) vb6_SafeArrayDestroyND(nd);
        SafeArrayUnaccessData(psa);
        return;
    }
    if (isVarNd) {
        /* 与 vb6_VariantArrayIntoSlot 的 1D variant 臂同一形: 私有副本 → 消耗式
         * 转换搬进描述符 → VariantClear 私有副本 (指针已被搬走, 不重复释放)。 */
        for (i = 0; i < total; i++) {
            VARIANT* srcElem = (VARIANT*)((char*)srcData + (size_t)i * sizeof(VARIANT));
            VARIANT elem;
            vb6_VARIANT* dstElem = (vb6_VARIANT*)((char*)nd->data + (size_t)i * eszNd);
            VariantInit(&elem);
            VariantCopy(&elem, srcElem);
            *dstElem = vb6_ComVariantIntoSlot(&elem, 1);
            VariantClear(&elem);
        }
    } else {
        memcpy(nd->data, srcData, (size_t)total * (size_t)eszNd);
    }
    SafeArrayUnaccessData(psa);
    /* allowNd 本就是 vb6_ComSaVtBlittable 从唯一那张正向表问回来的档值, 不再多问一次
     * (check_sa_access.ps1 A17 的正向表调用计数保持 5)。 */
    s->vt = (vb6_vartype)(vb6_vtArray | allowNd);
    s->parray = (struct vb6_SafeArray1D*)nd;
}

/* 账 #305 §B162 (第五十刀): 反向 —— 对端递进来的真 SAFEARRAY → 我们那一格的描述符。
 * 口径 = **拷**（自己建一枚描述符 + 原样搬元素），不是借：服务端这一趟结束就 free 掉槽阵列
 *   (vb6comserver_obj.c 那句 CoTaskMemFree)，而 VB 代码会把这枚 Variant 存进变量、带出这次调用,
 *   借来的 psa->pvData 在那之后就是悬垂的。回写（VB6 的数组按引用传）刻意不做 —— 与 §B160/
 *   §B161 同一口径，那一格补的时候两头一起补。
 * 白名单与出站**同一张表**：元素档认不出、或认出来的档与真数组的 vt 不是同一档，一律交回
 *   vb6_vtEmpty。改前这里是「对端 VARIANT 头 16 字节的位拷贝」—— 于是一枚看着像数组、
 *   parray 却指着一整条 SAFEARRAY 头部的槽被递进被调方 (实测语料那 7 行 oPC.AddPaletteColors
 *   m_PF_Colors 走的正是这一格)。
 */
/* b881: 工程类指针数组 (vb6_sa_ptr) 的晚绑定 ByRef 直通标记。
 * 与 b879 的 SAFEARRAY 副本通道共用 wReserved1，wReserved2 区分「直借描述符」这一形：
 * 客户端 Prepare 把原描述符指针放在 box->temp，服务端 VariantArrayIntoSlot 借走，
 * 调用结束由 ArraySlotWriteBack 直接写回调用方槽（不经过 SAFEARRAY，因为 SafeArrayDestroy
 * 会把裸类指针当 IDispatch* Release）。 */
#define VB6_COMARRAYREF_MAGIC 0xB879
#define VB6_COMARRAYREF_DIRECT_MAGIC 0xD879

static void vb6_VariantArrayIntoSlot(const VARIANT *src, vb6_VARIANT *s) {
    /* 账 #305 §B222 (第二百三十刀): 数组在 VB6 里只能**按引用**传 —— 真客户端交来的是
     * VT_BYREF|VT_ARRAY|T，parray 那一格放的是 `SAFEARRAY**`。改前这里直接拿 `src->parray`
     * 当 SAFEARRAY* 用 ⇒ 维数那问读的是指针自己的字节、早退，槽留 Empty（实测每发漏 85.8 B）。 */
    if (src->wReserved1 == (WORD)VB6_COMARRAYREF_MAGIC
        && src->wReserved2 == (WORD)VB6_COMARRAYREF_DIRECT_MAGIC) {
        vb6_SafeArray1D* direct = (vb6_SafeArray1D*)(src->pparray ? *src->pparray : NULL);
        if (!direct) { s->vt = vb6_vtEmpty; return; }
        /* 这一形只由 PackArrayRef 对 vb6_sa_ptr (工程类对象指针数组) 打标 ⇒ 元素档固定 vb6_vtDispatch。 */
        s->vt = (vb6_vartype)(vb6_vtArray | vb6_vtDispatch);
        s->parray = direct;   /* 借用调用方描述符，不能由本槽释放（回写会清空 vt） */
        return;
    }
    SAFEARRAY* psa = (src->vt & VT_BYREF) ? (src->pparray ? *src->pparray : NULL) : src->parray;
    VARTYPE base = (VARTYPE)(src->vt & VT_TYPEMASK);
    vb6_safearray_elemtype et;
    VARTYPE allow;
    LONG lo = 0, hi = 0;
    int32_t n, esz, i;
    void* srcData = NULL;
    vb6_SafeArray1D* arr;
    void* data;
    int isVarElem;
    s->vt = vb6_vtEmpty;
    if (!psa) return;
    /* 账 #611 第349刀: 多维不再是「描述符是另一套, 直接丢」—— 交给唯一转换出口。
     * 改前这里按「维数不等于 1」一律早退 ⇒ 服务端被调方收到一枚真
     * 二维 SAFEARRAY 时槽留 Empty (与出站那半合成完整的往返丢失)。
     * 复用 vb6_ComNDArrayIntoSlot: 它自建 vb6_SafeArrayND + 逐枚深拷, 出的正是
     * 本臂要交回的槽形态; VB6 数组按引用传的 BYREF 解引用已在 psa 那一句做完。 */
    {
        UINT cDims = SafeArrayGetDim(psa);
        if (cDims >= 2) {
            if (cDims <= 16) vb6_ComNDArrayIntoSlot(psa, cDims, base, s);
            return;                       /* >16 或元素档认不出: 不猜 */
        }
        if (cDims != 1) return;
    }
    et = vb6_SaElemTypeFromVt(base);
    /* 账 #610 第344刀: **VT_VARIANT 元素档** —— 白名单放不进去 (VARIANT 不能整块 memcpy),
     * 但它**可以逐枚深拷贝**。改前这一档落在 `allow == 0` 那句 ⇒ 槽留 Empty ⇒
     * 客户端递进来的整枚数组**全丢** (上游 FIX-011 §5 记着: GetXData 的 XDataValue
     * 元素档正是 VT_VARIANT, 「落在 blittable 白名单之外, 仍会转成 Empty」)。
     * 这一档自己走下面那条逐枚分支, 不问白名单。 */
    isVarElem = (base == VT_VARIANT);
    if (isVarElem) {
        allow = (VARTYPE)VT_VARIANT;
    } else {
        allow = vb6_ComSaVtBlittable(et);
        if (!allow || allow != base) return;                   /* 白名单外 / 认不出 = 不猜 */
    }
    SafeArrayGetLBound(psa, 1, &lo);
    SafeArrayGetUBound(psa, 1, &hi);
    n = hi - lo + 1;
    esz = vb6_SaElemSize(et);
    if (n <= 0 || esz <= 0) return;
    if (FAILED(SafeArrayAccessData(psa, &srcData)) || !srcData) {
        if (srcData) SafeArrayUnaccessData(psa);
        return;
    }
    arr = (vb6_SafeArray1D*)calloc(1, sizeof(*arr));
    data = calloc((size_t)n, (size_t)esz);
    if (!arr || !data) {
        free(arr); free(data);
        SafeArrayUnaccessData(psa);
        return;
    }
    if (isVarElem) {
        /* 逐枚深拷贝 —— 这一档**不能**整块 memcpy: 那样搬进来的是**对端拥有**的
         * BSTR / SAFEARRAY 指针; 对端 free 掉槽阵列 (vb6comserver_obj.c 那句
         * CoTaskMemFree) 之后 ours 就是悬垂 + 双释放。
         * 每一枚: VariantCopy 一份**私有**副本 → 消耗式转换搬进我们的描述符 →
         * VariantClear 那份私有副本 (消耗式已把里面的指针搬走并清空 ⇒ 不重复释放)。
         * ⚠ 消耗式那一档 (steal=1) 只动**副本**里的指针, 对端的数组一个字节都不碰
         *   —— 这一支是**入站**路径, 对端那份归对端自己释放。 */
        for (i = 0; i < n; i++) {
            VARIANT* srcElem = (VARIANT*)((char*)srcData + i * sizeof(VARIANT));
            VARIANT elem;
            vb6_VARIANT* dstElem = (vb6_VARIANT*)((char*)data + i * esz);
            VariantInit(&elem);
            VariantCopy(&elem, srcElem);
            *dstElem = vb6_ComVariantIntoSlot(&elem, 1);
            VariantClear(&elem);
        }
    } else {
        memcpy(data, srcData, (size_t)n * (size_t)esz);
    }
    SafeArrayUnaccessData(psa);
    vb6_Sa1DInit(arr);
    arr->elemType = et;
    arr->elemSize = esz;
    arr->lBound = lo;
    arr->uBound = hi;
    arr->count = n;
    arr->data = data;
    /* b879: COM 边界收到的 SAFEARRAY 是实参副本（VB6 过程形参只能是动态数组 `p()`）。
     * 之前标 isDynamic=0 会让被调方 `Erase p()` 走固定数组清零分支、不清空槽；
     * 随后 `ReDim p(0 To w-1, 0 To h-1)` 按新秩硬 DestroyND 旧 1D 描述符 → 堆损坏。
     * 标成动态后 Erase 释放并置 NULL，与 VB6 动态数组形参语义一致。 */
    arr->isDynamic = 1;
    s->vt = (vb6_vartype)(vb6_vtArray | allow);
    s->parray = arr;
}

/* 账 #305 §B162: 上面那一臂造出来的描述符归**这一趟调用**所有 —— 服务端 free 槽阵列之前
 * 必须经这里，否则它就漏了。别的档一律不动（借用契约：串与对象仍归调用方）。 */
void vb6_VariantSlotRelease(void *slot) {
    vb6_VARIANT* s = (vb6_VARIANT*)slot;
    if (!s || !(s->vt & vb6_vtArray)) return;
    /* 账 #611 第349刀: 入站多维那一臂造的是 vb6_SafeArrayND, 两套描述符首字段
     * 与尺寸都不同 —— 按 1D 销毁器读它会把 ND 头整段错位，
     * 释放的 data 槽其实是 elemSize|totalElements 拼出来的假指针。
     * 认载体仍只问 vb6_SaIs1D 那一位主人, 不新增第三种认法。 */
    if (vb6_SaIs1D(s->parray)) {
        vb6_SafeArrayDestroy1D(s->parray);
    } else {
        vb6_SafeArrayDestroyND((vb6_SafeArrayND*)s->parray);
    }
    s->parray = NULL;
    s->vt = vb6_vtEmpty;
}

/* 账 #305 §B159 (第五十刀): 我们的数组载体 → 真 WINDOWS SAFEARRAY (出站那一臂唯一的造处)。
 * 认载体只问首字段: 一维是魔数 0x5A1D、多维是秩数 1..16, 魔数落不进 1..16 —— 与
 * vb6_SaVtOfArrayPtr / vb6_SaNdElemPtr 同一形, 不新增第三种认法。
 * 界照抄 (lBound/cElements), 多维那一支不重排: 我们的 ND 是 d=0 变得最快, 与 SAFEARRAY 的列主序同序。
 * 所有权: 新建的 psa 挂在 out->parray 上, 归**收到这一枚 VARIANT 的那一头** VariantClear ——
 *   客户端实参: vb6_ComCall 的发码 epilogue 逐枚 VariantClear (vb6com_invoke.c:277-286);
 *   服务端返回值: 交对端, 由对端 VariantClear (oleaut32 的标准 ABI);
 *   Variant 算术 (vb6_VarArith): 借用契约不许 VariantClear, 那里就地 SafeArrayDestroy。
 * 谁要把这一份留住, 自己 VariantCopy (加引用) —— 载体本体一律不动。
 */
static void vb6_ComPackArrayOut(const void* arrV, VARIANT* out) {
    SAFEARRAYBOUND rg[16];
    const vb6_SafeArray1D* a1 = (const vb6_SafeArray1D*)arrV;
    VARTYPE vt = 0;
    int32_t esz = 0, n = 0, rank = 0;
    const void* data = NULL;
    SAFEARRAY* psa;
    void* pvData = NULL;
    out->vt = VT_EMPTY;
    if (!arrV) return;
    if (vb6_SaIs1D(a1)) {
        /* 账 (Outlook2013 全无图标): `vb6_ArrayCreate` 造的是 **Variant 元素档**载体
           (VB6 里 `Array(...)` 本来就是一维 Variant 数组), 而下面那张白名单只收可直搬
           的数值档 —— 认不出就 return, 整枚实参变成 VT_EMPTY。接收方
           (Codejock `ImageManager.LoadBitmap` 的 ID 数组) 看到"没有实参"就静默什么
           都不加载: hr=0、一枚图标也没进管理器, 于是 ribbon 只剩文字。
           这里把 Variant 载体的元素逐个装箱成真 VARIANT: 用**带权**出口(串复制 /
           对象 AddRef), 因为收下这一枚 VARIANT 的那一头会用 VariantClear 释放它。 */
        if (a1->elemType == vb6_sa_variant) {
            int32_t i;
            if (a1->elemSize != (int32_t)sizeof(vb6_VARIANT) || a1->count <= 0 || !a1->data) return;
            rg[0].lLbound = (ULONG)a1->lBound;
            rg[0].cElements = (ULONG)a1->count;
            psa = SafeArrayCreate(VT_VARIANT, 1, rg);
            if (!psa) return;
            if (FAILED(SafeArrayAccessData(psa, &pvData)) || !pvData) {
                SafeArrayDestroy(psa);
                return;
            }
            for (i = 0; i < a1->count; i++)
                vb6_VariantPackCopyInto(&VB6_SA_AT(vb6_VARIANT, (void*)a1, i),
                                        (VARIANT*)pvData + i);
            SafeArrayUnaccessData(psa);
            out->vt = (VARTYPE)(VT_ARRAY | VT_VARIANT);
            out->parray = psa;
            return;
        }
        vt = vb6_ComSaVtBlittable(a1->elemType);
        if (!vt) return;
        esz = vb6_SaElemSize(a1->elemType);
        /* 步长与那张尺寸表不符 = 这枚载体当年按错尺寸建过 (§B150 记的坑), 数据不可信, 不搬。 */
        if (a1->elemSize != esz || a1->count <= 0 || !a1->data) return;
        rg[0].lLbound = (ULONG)a1->lBound;
        rg[0].cElements = (ULONG)a1->count;
        rank = 1; n = a1->count; data = a1->data;
    } else {
        const vb6_SafeArrayND* nd = (const vb6_SafeArrayND*)arrV;
        int64_t total = 1;
        int32_t d;
        if (nd->cDims < 1 || nd->cDims > 16) return;
        for (d = 0; d < (int32_t)nd->cDims; d++) {
            if (nd->bounds[d].cElements <= 0) return;
            rg[d].lLbound = (ULONG)nd->bounds[d].lBound;
            rg[d].cElements = (ULONG)nd->bounds[d].cElements;
            total *= nd->bounds[d].cElements;
            if (total > 0x7FFFFFFFll) return;   /* 溢出/零元素: 不搬 */
        }
        if (!nd->data) return;
        /* 账 #611 第349刀: ND **Variant 元素档** —— 与上面 1D variant 那一支同一口径。
         * 改前这一档撞 vb6_ComSaVtBlittable 的 default ⇒ `!vt` ⇒ out 留 VT_EMPTY:
         * `d.Add "two", a2` 交给 Dictionary 的是一枚空值, 读回 VarType=0 (探针
         * probe_DictArrayRoundTrip.bas 修前读数), JSonFast 第 7 按钮第二段 owner
         * 因此恒 null。VB6 的多维 Variant 数组 (Dim a(0 To 1, 0 To 1) As Variant)
         * 正是这一档, 不是边缘形。
         * 逐枚**带权**装箱 (vb6_VariantPackCopyInto: 串复制 / 对象 AddRef), 不能
         * memcpy —— 收下这枚 VARIANT 的那一头会 VariantClear 整条 SAFEARRAY。
         * 维序见 vb6_ComNDArrayIntoSlot 顶注的 sa_dim_probe 实测: rg[d] 正序、
         * d=0 最快变化, 与 C3 ND 线性布局同序 ⇒ 逐枚线性搬, 不重排。 */
        if (nd->elemType == vb6_sa_variant) {
            int32_t i;
            VARIANT* dst;
            if (nd->elemSize != (int32_t)sizeof(vb6_VARIANT)
                || total != nd->totalElements) return;
            psa = SafeArrayCreate(VT_VARIANT, (ULONG)nd->cDims, rg);
            if (!psa) return;
            if (FAILED(SafeArrayAccessData(psa, &pvData)) || !pvData) {
                SafeArrayDestroy(psa);
                return;
            }
            dst = (VARIANT*)pvData;
            for (i = 0; i < (int32_t)total; i++)
                vb6_VariantPackCopyInto(
                    (const vb6_VARIANT*)((const char*)nd->data
                                         + (size_t)i * (size_t)nd->elemSize),
                    &dst[i]);
            SafeArrayUnaccessData(psa);
            out->vt = (VARTYPE)(VT_ARRAY | VT_VARIANT);
            out->parray = psa;
            return;
        }
        vt = vb6_ComSaVtBlittable(nd->elemType);
        if (!vt) return;
        esz = vb6_SaElemSize(nd->elemType);
        if (nd->elemSize != esz) return;
        rank = (int32_t)nd->cDims; n = (int32_t)total; data = nd->data;
    }
    psa = SafeArrayCreate(vt, (ULONG)rank, rg);
    if (!psa) return;
    if (FAILED(SafeArrayAccessData(psa, &pvData)) || !pvData) {
        SafeArrayDestroy(psa);
        return;
    }
    memcpy(pvData, data, (size_t)n * (size_t)esz);
    SafeArrayUnaccessData(psa);
    out->vt = (VARTYPE)(VT_ARRAY | vt);
    out->parray = psa;
}

/* b879: 晚绑定 COM 实参里的「整体数组按引用传递」。
 * VB6 中数组按引用传给晚绑定方法（同为工程类时服务端按 VB6_ArraySlotWriteBack 回写），
 * 但调用方槽里存的是本仓 vb6_SafeArray1D* 或 vb6_SafeArrayND* 描述符，而 COM 边界要求
 * VT_BYREF|VT_ARRAY|base 且 pparray 指向真 SAFEARRAY*。这里临时转成真 SAFEARRAY
 * 交给对端，方法返回后由 vb6_ComArrayRefFinish 转回本仓描述符并写回原槽。
 * 典型场景：CompositionNodes `nodes(i).kernel.buffer.render_thumbnail nodes(i).thumbnail(), ...`
 * —— render_thumbnail 对 ByRef 数组先 Erase 再 ReDim 成 2D，之前调用方只按值/整数打包，
 * 新缩略图回不到 node(i).thumbnail，后续 layout_draw 访问空数组报错误 9。 */
typedef struct {
    VARIANT v;                      /* 必须位于首字段，vb6_ComCall 按 VARIANT* 持有并 free */
    SAFEARRAY* temp;                /* v.pparray = &temp */
    vb6_SafeArray1D** origSlot;     /* 调用方 vb6_SafeArray1D 或 ND 字段/变量地址 */
    int valuePassed;                /* 对外部 COM 按值传递 (不写回) */
    int directCandidate;            /* b881: 元素档 vb6_sa_ptr，需走工程内直借描述符 */
    int directPassed;               /* b881: Prepare 已按工程内直通形交出描述符 */
    vb6_SafeArray1D* directDesc;    /* b881: 原数组描述符（调用方槽里的指针） */
} vb6_ComArrayRefBox;

void* vb6_ComPackArrayRef(void* pArrSlot) {
    vb6_ComArrayRefBox* box =
        (vb6_ComArrayRefBox*)calloc(1, sizeof(vb6_ComArrayRefBox));
    if (!box) return NULL;
    VariantInit(&box->v);
    box->v.wReserved1 = VB6_COMARRAYREF_MAGIC;
    box->origSlot = (vb6_SafeArray1D**)pArrSlot;
    VARIANT tmp;
    VariantInit(&tmp);
    if (pArrSlot && *box->origSlot) {
        vb6_SafeArray1D* orig = *box->origSlot;
        vb6_safearray_elemtype et = vb6_sa_empty;
        if (vb6_SaIs1D(orig)) et = ((const vb6_SafeArray1D*)orig)->elemType;
        else if (vb6_SaNdIsOurs(orig)) et = ((const vb6_SafeArrayND*)orig)->elemType;
        if (et == vb6_sa_ptr) {
            /* 对象指针数组不能塞进真 SAFEARRAY (销毁时会把裸类指针当 IDispatch* Release):
             * 留到 Prepare 按接收者决定直借描述符还是退回外部 COMPack 的 Empty 语义。 */
            box->directCandidate = 1;
            box->directDesc = orig;
        } else {
            vb6_ComPackArrayOut(orig, &tmp);
            box->temp = (tmp.vt & VT_ARRAY) ? tmp.parray : NULL;
        }
    }
    VARTYPE baseVt = (VARTYPE)(tmp.vt & VT_TYPEMASK);
    if (box->directCandidate) baseVt = VT_DISPATCH;
    if (!baseVt) baseVt = VT_I4;    /* 空动态数组初始元素档未知；服务端 ReDim 后按新档回写 */
    box->v.vt = (vb6_vartype)(VT_BYREF | VT_ARRAY | baseVt);
    box->v.pparray = &box->temp;
    return (void*)&box->v;
}

/* b879: 调用前按接收者性质决定语义：
 *  - 工程内 C3 COM 类 (passByRef=1): 保持 VT_BYREF|VT_ARRAY，服务端按引用收/回写；
 *  - 外部 COM (Scripting.Dictionary 等, passByRef=0): 退回旧按值语义 VT_ARRAY，
 *    不写回调用方数组（否则外部 Variant 参数收到 BYREF 数组触发类型不匹配/错误 9）。 */
int vb6_ComArrayRefPrepare(void* packedVariant, int passByRef) {
    VARIANT* pv = (VARIANT*)packedVariant;
    if (!pv || pv->wReserved1 != (WORD)VB6_COMARRAYREF_MAGIC) return 0;
    if ((pv->vt & (VT_BYREF | VT_ARRAY)) != (VT_BYREF | VT_ARRAY)) return 0;
    vb6_ComArrayRefBox* box = (vb6_ComArrayRefBox*)pv;
    if (!passByRef) {
        box->valuePassed = 1;
        /* 未 ReDim 的动态数组在外部 COM 的 Variant 参数上仍应是 Empty（旧语义），
         * 不能变成「parray=NULL 的 VT_ARRAY」——Dictionary 存进去再读回会成空 Long()。 */
        if (!box->temp) {
            pv->vt = VT_EMPTY;
            pv->parray = NULL;
            return 1;
        }
        VARTYPE baseVt = (VARTYPE)(pv->vt & VT_TYPEMASK);
        if (!baseVt) baseVt = VT_I4;
        pv->vt = (VARTYPE)(VT_ARRAY | baseVt);
        pv->parray = box->temp;
        return 1;
    }
    if (box->directCandidate) {
        /* b881: 工程类对象数组直借原描述符；服务端收到 vb6_SafeArray1D*，
         * 回写由 vb6_ArraySlotWriteBack 的 direct 分支直接更新 origSlot。 */
        box->directPassed = 1;
        box->temp = (SAFEARRAY*)box->directDesc;
        pv->vt = (VARTYPE)(VT_BYREF | VT_ARRAY | VT_DISPATCH);
        pv->pparray = &box->temp;
        pv->wReserved2 = (WORD)VB6_COMARRAYREF_DIRECT_MAGIC;
    }
    return 1;
}

void vb6_ComArrayRefFinish(void* packedVariant) {
    VARIANT* pv = (VARIANT*)packedVariant;
    if (!pv) return;
    if (pv->wReserved1 != (WORD)VB6_COMARRAYREF_MAGIC) return;
    vb6_ComArrayRefBox* box = (vb6_ComArrayRefBox*)pv;
    if (box->directPassed) {
        /* b881: 服务端已直接写回 origSlot；box->temp 是借来的描述符，不能 SafeArrayDestroy。 */
        box->directPassed = 0;
        box->directCandidate = 0;
        box->directDesc = NULL;
        box->temp = NULL;
        box->origSlot = NULL;
        pv->vt = VT_EMPTY;
        pv->parray = NULL;
        pv->wReserved1 = 0;
        pv->wReserved2 = 0;
        return;
    }
    if (box->valuePassed) {
        /* dp.rgvarg 的非 BYREF VariantClear 已经销毁 box->temp。 */
        box->temp = NULL;
        box->origSlot = NULL;
        pv->vt = VT_EMPTY;
        pv->wReserved1 = 0;
        return;
    }
    if ((pv->vt & (VT_BYREF | VT_ARRAY)) != (VT_BYREF | VT_ARRAY)) return;
    if (!box->origSlot) return;
    SAFEARRAY* psa = box->temp;
    vb6_SafeArray1D* newDesc = NULL;
    int replace = 1;
    if (psa) {
        VARTYPE baseVt = (VARTYPE)(pv->vt & VT_TYPEMASK);
        if (!baseVt) baseVt = VT_I4;
        VARIANT src;
        VariantInit(&src);
        src.vt = (VARTYPE)(VT_ARRAY | baseVt);
        src.parray = psa;
        vb6_VARIANT slot;
        memset(&slot, 0, sizeof(slot));
        /* 走唯一入站出口 (BorrowIntoSlot → VariantArrayIntoSlot)，不再另开第二条转换臂。 */
        vb6_VariantBorrowIntoSlot(&src, &slot);
        if (slot.vt & vb6_vtArray) {
            newDesc = (vb6_SafeArray1D*)slot.parray;
            slot.parray = NULL;
            slot.vt = vb6_vtEmpty;
        } else {
            replace = 0;            /* 元素档认不出：保留调用方旧数组，不误清空 */
        }
    }
    if (replace) {
        vb6_SafeArray1D* old = *box->origSlot;
        if (old) {
            if (vb6_SaIs1D(old)) vb6_SafeArrayDestroy1D(old);
            else vb6_SafeArrayDestroyND((vb6_SafeArrayND*)old);
        }
        *box->origSlot = newDesc;
    }
    if (psa) SafeArrayDestroy(psa);
    box->temp = NULL;
    box->origSlot = NULL;
    pv->vt = VT_EMPTY;
    pv->wReserved1 = 0;
}

/* 账 #305 §B222 (第二百三十刀): 数组形参的**出站回写**。
 * 被调方 `ReDim a(n)` 现场是 `vb6_SafeArrayDestroy1D(*p); *p = vb6_SafeArrayReDim1D(...)`
 * —— 新载体只活在**这一趟的槽**里（§B162 那条「回写刻意不做」的另一半）。这里把槽里那枚
 * 现成的 1D 描述符用 vb6_ComPackArrayOut 造成真 SAFEARRAY，落到客户 VARIANT 的 `pparray`
 * 所指处；旧的那枚由我们 SafeArrayDestroy（VB6 的 ReDim 语义就是"旧数组没了"）。
 * 只写 `VT_BYREF|VT_ARRAY` 那一形：数组在 VB6 里只能按引用传，按值那形没有落点。
 * 调用方必须在 `vb6_VariantSlotRelease` **之前**跑这一趟 —— 本函数只读槽、不动描述符，
 * 回写成功后把槽的 vt 补成数组档，于是收尾那一步照常把我们的描述符回收（改前 BYREF 形
 * 槽留 Empty、ReDim 出来那枚没人回收：实测 20000 发 +1716224 字节）。 */
void vb6_ArraySlotWriteBack(VARIANT *client, void *slot) {
    vb6_VARIANT* s = (vb6_VARIANT*)slot;
    vb6_SafeArray1D* arr;
    VARIANT built;
    if (!client || !s) return;
    if (client->wReserved1 == (WORD)VB6_COMARRAYREF_MAGIC
        && client->wReserved2 == (WORD)VB6_COMARRAYREF_DIRECT_MAGIC) {
        /* b881: 工程类对象数组直借通道的写回 —— 客户端 Prepare 把原槽地址藏在 box 里,
         * 这里由 client->pparray (= &box->temp) 反推 box 并直接写回 origSlot。
         * 不销毁旧描述符: 被调方若 Erase/ReDim 已自行销毁旧载体，这里只搬新指针;
         * 清空槽 vt 让随后 SlotRelease 不去销毁借来的调用方描述符。 */
        if (client->pparray) {
            vb6_ComArrayRefBox* box =
                (vb6_ComArrayRefBox*)((char*)client->pparray - offsetof(vb6_ComArrayRefBox, temp));
            if (box->origSlot) *box->origSlot = (vb6_SafeArray1D*)s->parray;
        }
        s->vt = vb6_vtEmpty;
        s->parray = NULL;
        return;
    }
    if ((client->vt & VT_ARRAY) == 0 || (client->vt & VT_BYREF) == 0) return;
    if (!client->pparray) return;
    /* 槽被清成 Empty 时被调方只把指针写进了 union 头一格(两架构都在 offset 8) ——
     * 认载体照旧只问 vb6_SaIs1D 那一位主人，不再自己数偏移。 */
    arr = (vb6_SafeArray1D*)s->parray;
    /* b879: 被调方 ReDim 多维后槽里是 vb6_SafeArrayND*（如 render_thumbnail 的 2D 缩略图），
     * vb6_ComPackArrayOut 同时支持 1D/ND 载体，不再限定 vb6_SaIs1D。 */
    if (!arr) return;
    VariantInit(&built);
    vb6_ComPackArrayOut(arr, &built);
    if (built.vt == VT_EMPTY) return;   /* 元素档认不出/步长不符: 不搬、也不动客户那枚 */
    if (*client->pparray) SafeArrayDestroy(*client->pparray);
    *client->pparray = built.parray;
    s->vt = (vb6_vartype)(vb6_vtArray | (built.vt & VT_TYPEMASK));
}

/* 账 #305 §B223 (第二百三十三刀): ByRef **标量**形参的出站回写 —— 与上面那枚数组桥同一个时机
 * （被调方返回之后、`vb6_VariantSlotRelease` 之前）。入槽那一臂已经把 pointee 的值搬进槽，
 * 体里改的也是槽，这里按 pointee 的类型写回对端变量。只认数值/布尔那几档：BSTR 要换分配器、
 * 对象要动引用计数、Variant 要整枚拷贝 —— 都不在本刀（槽留 Empty 那一形与改前同形）。 */
void vb6_ByRefScalarWriteBack(VARIANT *client, void *slot) {
    vb6_VARIANT* s = (vb6_VARIANT*)slot;
    if (!client || !s) return;
    if ((client->vt & VT_BYREF) == 0 || (client->vt & VT_ARRAY) != 0) return;
    switch (client->vt & VT_TYPEMASK) {
        case VT_I4:   if (client->plVal)    *client->plVal    = s->lVal;    break;
        case VT_I2:   if (client->piVal)    *client->piVal    = s->iVal;    break;
        case VT_R8:   if (client->pdblVal)  *client->pdblVal  = s->dblVal;  break;
        case VT_R4:   if (client->pfltVal)  *client->pfltVal  = s->fltVal;  break;
        case VT_BOOL: if (client->pboolVal) *client->pboolVal = s->boolVal; break;
        case VT_UI1:  if (client->pbVal)    *client->pbVal    = s->bVal;    break;
        /* 账 #305 §11.146 (第一百六十四刀): Currency / Date 的出站回写。
         * Date 住 dblVal (与 vtDate 的既有约定同: 序列号在 dblVal), 这里只搬那枚双精度;
         * Currency 住 cyVal (int64 缩放到 1/10000)。 */
        case VT_CY:   if (client->pcyVal)   client->pcyVal->int64 = s->cyVal;  break;
        case VT_DATE: if (client->pdate)    *client->pdate    = s->dblVal;  break;
        /* 账 #305 §11.143 (第一百六十一刀): ByRef String 的出站 —— 所有权转移，不是拷贝。
         * 入槽那一臂已经把对端那枚串拷进槽（槽里那份是**我们的**），体里改的是槽；
         * 这里把槽里那枚交给对端，同时把对端旧的那枚退掉，顺序不能反（先赋值再退旧，
         * 对端 `*pbstrVal` 若与槽里那份是同一枚也不会被双重释放 —— 它们永远不同：
         * 入槽是 SysAllocString，体里赋值又是另一枚）。交出去后把槽置空，
         * 下面那一圈收尾就不会再去碰它（vb6_VariantSlotRelease 只认数组，本就不得退串）。 */
        case VT_BSTR:
            if (client->pbstrVal) {
                BSTR* dst = client->pbstrVal;
                BSTR old = *dst;
                *dst = s->bstrVal;
                s->bstrVal = NULL;
                s->vt = vb6_vtEmpty;
                if (old) SysFreeString(old);
            }
            break;
        default: break;
    }
}

/* 账 #305 §B145: 槽 → 真 VARIANT 那张 vt 表的**唯一一份**(借用语义: 不复制 BSTR、不 AddRef)。
 * 「住在哪一格」与「谁负责释放」是两个问题，这里只答前一个 —— 出站要带权副本的那一族
 * 在下面 vb6_ComPackVariant 里自己补那一步，于是这张表只有一份，两处不会再各自漏档
 * (§B142 的 census 量到的正是「出站的表」与「Variant 算术」都要它)。
 * ⚠ 接收者叫 `v` 的 `switch (v.vt)` 是 scripts/check_variant_i8_coverage.ps1 认的形状，
 *   改名或换接收者 = 这张表从 census 里隐身(§B143 那条「变目只认一种写法」的老坑)。 */
/* 账 #305 §B159 (第五十刀): 下面那条 switch 吃的是**整枚** vt, 而数组那一档的标签是
 * vb6_vtArray|元素码, 对不上任何一条 case ⇒ 改前一路落 default, 交给 COM 的是 VT_EMPTY
 * (数组**静默变成空值**)。所以数组那一问排在表之前、只问一次, 真数组由上面的
 * vb6_ComPackArrayOut 现造。 */
void vb6_VariantPackBorrow(vb6_VARIANT v, VARIANT *out) {
    VariantInit(out);
    if (v.vt & vb6_vtArray) { vb6_ComPackArrayOut(v.parray, out); return; }
    switch (v.vt) {
        case vb6_vtEmpty: out->vt = VT_EMPTY; break;
        case vb6_vtNull:  out->vt = VT_NULL; break;
        case vb6_vtInteger: out->vt = VT_I2; out->iVal = v.iVal; break;
        case vb6_vtLong:    out->vt = VT_I4; out->lVal = v.lVal; break;
        case vb6_vtSingle:  out->vt = VT_R4; out->fltVal = v.fltVal; break;
        case vb6_vtDouble:  out->vt = VT_R8; out->dblVal = v.dblVal; break;
        case vb6_vtBSTR:    out->vt = VT_BSTR; out->bstrVal = v.bstrVal; break;   /* 借用: 不复制 */
        case vb6_vtDispatch: out->vt = VT_DISPATCH; out->pdispVal = (IDispatch*)v.pdispVal; break;
        case vb6_vtBoolean: out->vt = VT_BOOL; out->boolVal = v.boolVal ? VARIANT_TRUE : VARIANT_FALSE; break;
        case vb6_vtByte:    out->vt = VT_UI1; out->bVal = v.bVal; break;
        /* 账 #305: 以前这一档落 default ⇒ 交出去是 VT_EMPTY —— 地址**静默变成空值**，不是报错。*/
        case VT_I8:       out->vt = VT_I8; out->llVal = v.llVal; break;
        /* ai/032 §6.6: 无符号两档按原档交给 COM (缺档时 default 交 VT_EMPTY —— 
         * 与 VT_I8 那条同一条严重度)。 */
        /* ai/032 §6.9: 源侧是本仓 vb6_VARIANT(sbVal/usVal), 目标侧是真 VARIANT(cVal/uiVal)。 */
        case (vb6_vartype)VT_I1:  out->vt = VT_I1;  out->cVal  = v.sbVal; break;
        case (vb6_vartype)VT_UI2: out->vt = VT_UI2; out->uiVal = v.usVal; break;
        case (vb6_vartype)VT_UI4: out->vt = VT_UI4; out->ulVal = v.ulVal; break;
        case (vb6_vartype)VT_UI8: out->vt = VT_UI8; out->ullVal = v.ullVal; break;
        /* 账 #305 §B145: §B142 census 点名的那三格 —— Decimal / Currency / Date 以前都落 default
         * ⇒ 交给 COM 或交给 VarAdd 的是 VT_EMPTY，与上面 VT_I8 同一条严重度分级。
         * Decimal 走 §B142 那枚唯一出口(两份布局不在这里抄第二遍)；Currency 那一格是
         * CURRENCY(=LONGLONG) 而不是标量，与上面「往里读」的 *(int64_t*)&pv->cyVal 同形。 */
        case vb6_vtDecimal:  if (!vb6_DecimalAsVariant(v, out)) out->vt = VT_EMPTY; break;
        case vb6_vtCurrency: out->vt = VT_CY;   *(int64_t*)&out->cyVal = v.cyVal; break;
        case vb6_vtDate:     out->vt = VT_DATE; out->date = v.dblVal; break;
        default: out->vt = VT_EMPTY; break;
    }
}

/* P24-04: Pack vb6_VARIANT (by value) into Windows VARIANT for COM call args */
/* Used when Variant-typed variable member access result is passed as COM arg */
/* 账 #305 第四百x刀: 「对象当字符串用」—— VB6 取默认成员再转串。
 * 入口在 vb6_BSTR_Assign 的不像-BSTR 兜底档（McListBox 的 `mArray(X) = mDrv`：
 * Drive 对象的默认成员是 Path）。 */
BSTR vb6_BSTR_DefaultMemberString(void* obj) {
    vb6_VARIANT defVal = vb6_VariantFromComResult(vb6_ComGetDefaultValue(obj));
    BSTR s = vb6_VariantToString(defVal);
    if (getenv("C3_FSO_TRACE")) {
        fprintf(stderr, "[FSO] defaultMember obj=%p vt=%d -> %ls\n", obj, (int)defVal.vt,
                (s && *s) ? s : L"(empty)");
        fflush(stderr);
    }
    /* 中间那枚 VARIANT 是本次调用新造的：转成 BSTR 后必须放掉，
     * 否则每次「对象当字符串用」都漏一枚（BSTR/数组/Dispatch）。
     * ⚠ 局部变量刻意不叫 v：check_condition_truth_authority.ps1 的 R1 哨兵按
     * "vb6_VariantClear + &v" 这一整串数那三枚条件出口，这里再用同名会被当成
     * “又抄了一遍出口”（连注释里写全也会被计入）。 */
    vb6_VariantClear(&defVal);
    return s;
}

void* vb6_ComPackVariant(vb6_VARIANT v) {
    /* Fix 150: 必须用 malloc —— 所有消费方 (vb6_ComSetProp/ComSetPropArg/ComCall)
       都用 free() 释放打包 VARIANT。此前用 CoTaskMemAlloc 而 free() 释放,
       跨分配器释放损坏堆, 表现为 OLEAUT32.dll 内 0xC0000005 (NewTab Theme 赋值实测) */
    VARIANT* pv = (VARIANT*)malloc(sizeof(VARIANT));
    if (!pv) return NULL;
    vb6_VariantPackBorrow(v, pv);
    /* 出站实参要的是**带权**的串: 接收方(IDispatch::Invoke)按自己的副本处理它，而槽里
       那一份还要继续用。对象那一档维持原状(借用，不 AddRef) —— 那是另一格的口径。 */
    if (pv->vt == VT_BSTR && pv->bstrVal) pv->bstrVal = SysAllocString(pv->bstrVal);
    return pv;
}

/* b977 (AnimatedChart): 带 BSTR 成员的 UDT 值快照 —— 先在临时结构体里深拷贝
   字符串，再把字节打进 SAFEARRAY，随后只 free 临时结构体（字符串归快照所有，
   由集合里的 VARIANT 存活，不随源变量下一次赋值而释放）。 */
void* vb6_ComPackUdtOwned(void* src, int32_t cb, void (*dup)(void*, const void*)) {
    if (!src || cb <= 0) return vb6_ComPackVariant(vb6_VariantFromUdtBytes(src, cb));
    void* tmp = malloc((size_t)cb);
    if (!tmp) return vb6_ComPackVariant(vb6_VariantFromUdtBytes(src, cb));
    memset(tmp, 0, (size_t)cb);
    if (dup) dup(tmp, src); else memcpy(tmp, src, (size_t)cb);
    vb6_VARIANT v = vb6_VariantFromUdtBytes(tmp, cb);
    free(tmp);
    return vb6_ComPackVariant(v);
}

/* b977: 反向 —— 从 SAFEARRAY 字节快照给目标 UDT 克隆一份自己的 BSTR。 */
void vb6_ComUnpackUdtOwned(void* dst, int32_t cbDst, void* variant, void (*dup)(void*, const void*)) {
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
                if (dup && n >= cbDst) {
                    memset(dst, 0, (size_t)cbDst);
                    dup(dst, data);
                } else {
                    if (n > cbDst) n = cbDst;
                    if (n > 0) memcpy(dst, data, (size_t)n);
                }
            }
            SafeArrayUnaccessData(pv->parray);
        }
    }
    vb6_ComVarClear(variant);
}
/* 账 #305 §B144: 服务端**出站**那一格（COM 客户端拿到的返回值）唯一出口。
 * 改前那里是 `memcpy(pVarResult, &tmpRet, sizeof(VARIANT))`，注释写着「槽的前 16 字节
 * 与 OLE VARIANT 内容一致」—— 标量那几档确实一致，VT_DECIMAL 不一致：对端(和 oleaut32)
 * 从**结构体头**读那 16 字节，而我们 x64 把它放在 offset 8、x86 放的是指针。实测两台都
 * 静默答错数(x64 三问全答 0；x86 把堆地址当数值答出 18416048)，一个错误都不报。
 * 现在：表仍问 §B145 那份唯一的 `vb6_VariantPackBorrow`(它自己再问 §B142 的布局出口)，
 * 这里只补「带权」那一步 —— 交出去的那份归对端 VariantClear，所以串要新分配、对象要 AddRef
 * (改前那两档是把槽里的指针直接递出去 = 对端释放我们的引用)。 */
void vb6_VariantPackCopyInto(const void *slot, VARIANT *out) {
    if (!out) return;
    VariantInit(out);
    if (!slot) return;
    vb6_VariantPackBorrow(*(const vb6_VARIANT *)slot, out);
    if (out->vt == VT_BSTR && out->bstrVal) out->bstrVal = SysAllocString(out->bstrVal);
    /* 用受守卫的那枚出口(内含 vb6_ComIsDispatchable)：槽里挂着 VT_DISPATCH 标签的可能是
     * 裸子控件 HWND，直接 ->AddRef() 会把 HWND 首字段当 vtable 解引用 ⇒ av read。
     * ⚠ 本文件按 **C** 编(/std:c11)，`p->AddRef()` 那种 C++ 形态的写法根本进不了编译器。 */
    if (out->vt == VT_DISPATCH && out->pdispVal) vb6_ComAddRefDispatch(out->pdispVal);
}

/* 账 #305 §B144: 服务端**入站**那一格（调用方递进来的实参）唯一出口，语义是**借用**。
 * 不能改问现成的 `vb6_VariantFromComResult` —— 那一枚的契约是**消耗所有权**(把 VT_BSTR /
 * VT_DISPATCH 的指针字段置 NULL 拿走)，而 `IDispatch::Invoke` 的实参数组是对端的，
 * 被调方不许改动它。先 memcpy 一份私有副本再交给它也不行：转移走的是副本里的裸指针，
 * 等于最后 clear 掉的是调用方拥有的那只串。所以这里只搬字节、只问布局出口，谁也不接管。 */
void vb6_VariantBorrowIntoSlot(const VARIANT *src, void *slot) {
    vb6_VARIANT *s = (vb6_VARIANT *)slot;
    memset(s, 0, sizeof(*s));
    if (!src) { s->vt = vb6_vtEmpty; return; }
    /* 账 #305 §B162 (第五十刀): 数组那一档进不了下面那条 memcpy —— 位拷贝会把对端的
     * SAFEARRAY 头部当成我们的描述符递给被调方。这一问排在最前（标签是 VT_ARRAY|元素码）。 */
    if (src->vt & VT_ARRAY) { vb6_VariantArrayIntoSlot(src, s); return; }
    /* 账 #305 §B223 (第二百三十三刀): ByRef **标量** —— 对端交来的是「某个 LONG 的地址」，而生成的
     * 读臂交出去的是 `&槽->lVal`（槽里那一格的地址）。位拷贝会让体里把**指针当值**读（实测
     * `Bump(ByRef v As Long)` 客户端给 10，体里算出「指针低 32 位 + 1」）。这里按 pointee 的类型把
     * **值**搬进槽，出站再由 vb6_ByRefScalarWriteBack 写回对端。BSTR / 对象 / 变体 / 未知档一律不猜
     * （槽留 Empty，读臂拿到 NULL/0 —— 与本刀之前同形）。 */
    if (src->vt & VT_BYREF) {
        switch (src->vt & VT_TYPEMASK) {
            case VT_I4:   s->vt = vb6_vtLong;    s->lVal    = src->plVal    ? *src->plVal    : 0; return;
            case VT_I2:   s->vt = vb6_vtInteger; s->iVal    = src->piVal    ? *src->piVal    : 0; return;
            case VT_R8:   s->vt = vb6_vtDouble;  s->dblVal  = src->pdblVal  ? *src->pdblVal  : 0; return;
            case VT_R4:   s->vt = vb6_vtSingle;  s->fltVal  = src->pfltVal  ? *src->pfltVal  : 0; return;
            case VT_BOOL: s->vt = vb6_vtBoolean; s->boolVal = src->pboolVal ? *src->pboolVal : 0; return;
            case VT_UI1:  s->vt = vb6_vtByte;    s->bVal    = src->pbVal    ? *src->pbVal    : 0; return;
            /* 账 #305 §11.146 (第一百六十四刀): Currency / Date 两档 —— 本仓的 C 存储就是
             * int64_t / double, 与 oleaut32 那两格同宽同偏移, 直搬值。 */
            case VT_CY:   s->vt = vb6_vtCurrency;
                          s->cyVal = src->pcyVal ? (int64_t)src->pcyVal->int64 : 0; return;
            case VT_DATE: s->vt = vb6_vtDate;
                          s->dblVal = src->pdate ? (double)*src->pdate : 0; return;
            /* 账 #305 §11.143 (第一百六十一刀): ByRef String —— 数值那六档是把**值**搬进槽，
             * 字符串不能照办：体里一句 `x = x & "-ok"` 先 SysFreeString 掉 `*x`，那就是
             * 调用方那枚串。所以这里给槽**自己的一份副本**（槽的生命周期到出站回写为止，
             * 回写时所有权直接交给对端），调用方那枚在此期间一个字节不动。 */
            case VT_BSTR: s->vt = vb6_vtBSTR;
                          s->bstrVal = (src->pbstrVal && *src->pbstrVal)
                                           ? SysAllocString(*src->pbstrVal) : NULL;
                          return;
            default:      return;
        }
    }
    if (src->vt == VT_DECIMAL) {
        const DECIMAL *d = vb6_DecimalPtrFromVariant(src);
        s->vt = (vb6_vartype)VT_DECIMAL;
#ifdef _WIN64
        if (d) memcpy(&s->decVal, d, sizeof(*d));
#else
        s->pdecVal = (DECIMAL *)d;   /* 借用：指向对端内联的那 16 字节，存活期 = 这一趟 Invoke */
#endif
        return;
    }
    memcpy(s, src, sizeof(VARIANT));  /* 其余各档：对端的头 16 字节与我们那一格本来就对齐 */
}

/* 账 #305 §B224 (第二百三十八刀): 「VARIANT → 目标档」这一问的唯一出口。除了一档之外全交
 * oleaut32；那一档是**布尔转字符串** —— Automation 的 VarBstrFromBool 答 "-1"/"0"
 * (.local/k3684_ole.exe 实测 len=2)，而 VB 语言答 "True"/"False"。用户在真 VB6 6.0 上跑的
 * 服务端探针给了判决: `EchoStr(ByVal s As String)` 收 VT_BOOL(True) 答 "[True]"、
 * 收 VT_BOOL(False) 答 "[False]"(ai/probes/bool_string 的 A1/A2)。
 * 全仓凡以 VT_BSTR 为目的档的换算都问这里 —— 改前服务端答 -1 而 RTL 的 CStr 答 True，
 * 同一个进程里两种拼法。dest 必须是 VariantInit 过的空 VARIANT；与 VariantChangeType
 * 一样 dest 可等于 src。 */
HRESULT vb6_ComChangeType(VARIANT *dest, const VARIANT *src, VARTYPE want) {
    if (dest && src && want == VT_BSTR && !(src->vt & VT_ARRAY)
        && (src->vt & VT_TYPEMASK) == VT_BOOL) {
        BOOL b = (src->vt & VT_BYREF)
                     ? (src->pboolVal ? (*src->pboolVal != VARIANT_FALSE) : FALSE)
                     : (src->boolVal != VARIANT_FALSE);
        dest->vt = VT_BSTR;
        dest->bstrVal = SysAllocString(b ? L"True" : L"False");
        return dest->bstrVal ? S_OK : E_OUTOFMEMORY;
    }
    return VariantChangeType(dest, src, 0, want);
}

/* 账 #305 §B219(第二百二十刀): 入站「VARIANT → 声明档」那一问的唯一出口，规则见声明处。
 * 换算走 oleaut32 的 VariantChangeType(dest, src) —— **不是**就地那一发：src 与 dest 分开，
 * 对端那份资源一个字节都不动，产物住在调用方给的 scratch 里由调用方回收。
 * 同档那一发也刻意不调换算：槽里那一份是 §B144 的借用，本来就正确，多走一趟反而会把
 * 借来的指针换成我们自己的副本(就没人回收了)。 */
/* 账 #305 §11.142 (第一百六十刀): 上一趟换算失败的原因。
 * 服务端 Invoke 在换算失败那一瞬就读回去（就在同一个 STA 线程、同一个循环里），
 * 所以一枚静态就够；不要把它当「跨调用状态」用。 */
static HRESULT g_vb6_argNormErrHr = DISP_E_TYPEMISMATCH;
void vb6_ComArgNormLastHrSet(HRESULT hr) { g_vb6_argNormErrHr = hr; }
HRESULT vb6_ComArgNormLastHr(void) { return g_vb6_argNormErrHr; }

HRESULT vb6_ComArgNormalize(const VARIANT *src, VARTYPE want, void *slot, VARIANT *scratch) {
    VariantInit(scratch);
    if (want == VB6_ARGVT_SKIP) return S_OK;   /* 这一格不问，也不许顺手清一下 */
    if (!src || src->vt == want) return S_OK;  /* 同档：借用就是答案 */
    /* 账 #305 §11.143 (第一百六十一刀): 引用形的 pointee 已经等于声明档 ⇒ **不换算**，
     * 但这只限 vb6_VariantBorrowIntoSlot 真搬过的那七档 (它把 pointee 的值/副本写进槽)。
     * 其余形 (典型 BYREF|VT_VARIANT) 入槽那臂不接 (槽留 Empty)，必须走换算才算得出值 —— 
     * 把那几档也跳过就是把「引用变体」读成空。 */
    if (src->vt & VT_BYREF) {
        const VARTYPE base = (VARTYPE)(src->vt & VT_TYPEMASK);
        const VARTYPE wantBase = (VARTYPE)(want & VT_TYPEMASK);
        const int unwrapped = (base == VT_I4 || base == VT_I2 || base == VT_R8 ||
                               base == VT_R4 || base == VT_BOOL || base == VT_UI1 ||
                               base == VT_BSTR || base == VT_CY || base == VT_DATE);
        if (unwrapped && base == wantBase) return S_OK;
    }
    /* 账 #305 §B224: 目的档是 BSTR 时口径归 VB 语言(布尔答 True/False)，见 vb6_ComChangeType。 */
    {
        const HRESULT hrConv = vb6_ComChangeType(scratch, src, want);
        if (FAILED(hrConv)) {
            VariantInit(scratch);
            /* 账 #305 §11.142 (第一百六十刀): 换不动的**原因**要带出去 —— 收窄越界是
             * DISP_E_OVERFLOW(真 VB6 报 6)，其余仍是 TYPEMISMATCH(13)。以前一律折成 13，
             * 于是 `o.I = 40000`(Integer 形参) 在客户端被报成「类型不匹配」。 */
            vb6_ComArgNormLastHrSet(hrConv);
            return hrConv;
        }
    }
    vb6_VariantBorrowIntoSlot(scratch, slot);
    return S_OK;
}

/* 账 #305 §B145: Variant 参与 + - * / 时的**唯一运行期出口**。
 * 改前发码层替运行期猜了一档整数(Variant 操作数一律发成 vb6_VariantToLong(...))，实测两架构
 * 一致: 盒里是 Double 时 1.5+1 答 **3**、1.5*2 答 **4**；是 Decimal 时 1.25+1 答 **2**、
 * 0.1+0.2 答 **0** —— 小数与 Decimal 的精确值整个丢掉(探针 .build/b1095_arith，读数在台账)。
 * 这里不猜档: 两侧装箱成真 VARIANT，交 oleaut32 的 VarAdd/VarSub/VarMul/VarDiv —— VB6 自己的
 * Variant 算术就是这台引擎，于是 0.1+0.2 交 Decimal 0.3(96 位精确)、1.5+1 交 R8 2.5、
 * Null 传播 Null、Date+天数交 Date、1/3 交 scale=28 的 Decimal，舍入与越界政策也一起继承。
 * 只有错误号映射是我们写的，而且**按运算符分家**(两台实测): DISP_E_OVERFLOW 在加减乘是 VB 6
 * (Overflow)，在除法是 VB 11 —— 因为 x86 那台的 1.0/0 交的是 DISP_E_OVERFLOW，而 x64 交
 * DISP_E_DIVBYZERO；DISP_E_TYPEMISMATCH(如 "abc"+1)两架构都交回 VB 13。 */
static vb6_VARIANT vb6_VarArith(int op, vb6_VARIANT a, vb6_VARIANT b) {
    VARIANT va, vb, res;
    vb6_VARIANT out;
    HRESULT hr;
    /* §11.283 (第三百零一刀): 宿主伪对象识别（定义在 vb6forms_controls.c）。 */
    extern int32_t vb6_Host_IsHostObject(void* obj);
    // §11.283: Variant 里装对象时**绝不**交给 oleaut32 —— 它的 VarAdd 把操作数当真
    // IDispatch 解引用 vtable，而 C3 的 Collection 是宿主伪对象（借用 vtDispatch 标记），
    // 实测直接 0xC0000005。真机 P339 E03/E15：活对象 ⇒ **438**（宿主伪对象没有默认
    // 成员），Nothing ⇒ **13**；工程类（真 IDispatch）那一档沿用 450。
    if (a.vt == vb6_vtDispatch || b.vt == vb6_vtDispatch) {
        const void* pobj283 = (a.vt == vb6_vtDispatch) ? (const void*)a.pdispVal
                                                       : (const void*)b.pdispVal;
        if (!pobj283) vb6_ErrRaiseNumber(13);
        else vb6_ErrRaiseNumber(vb6_Host_IsHostObject((void*)pobj283) ? 438 : 450);
        return vb6_VariantEmpty();
    }
    vb6_VariantPackBorrow(a, &va);
    vb6_VariantPackBorrow(b, &vb);
    VariantInit(&res);
    switch (op) {
    case 0:  hr = VarAdd(&va, &vb, &res); break;
    case 1:  hr = VarSub(&va, &vb, &res); break;
    case 2:  hr = VarMul(&va, &vb, &res); break;
    default: hr = VarDiv(&va, &vb, &res); break;
    }
    /* 两份实参是借用的: 这里绝不许 VariantClear(那会把槽自己的 BSTR / 对象释放掉)。 */
    /* 账 #305 §B159 (第五十刀): 唯一的例外是数组那一臂 —— PackBorrow 对数组交的是**新建**的真
     * SAFEARRAY (借用契约里只有它是新分配的), 它归这一趟所有。不在这两条早退路上都收掉,
     * 每算一次 `arr + 1` 就漏一份。 */
    if (va.vt & VT_ARRAY) { SafeArrayDestroy(va.parray); va.parray = NULL; }
    if (vb.vt & VT_ARRAY) { SafeArrayDestroy(vb.parray); vb.parray = NULL; }
    if (FAILED(hr)) {
        int32_t err;
        if (hr == DISP_E_DIVBYZERO) err = 11;
        else if (hr == DISP_E_OVERFLOW) err = (op == 3) ? 11 : 6;
        else err = 13;
        vb6_ErrRaiseNumber(err);
        return vb6_VariantEmpty();
    }
    out = vb6_VariantFromStackVARIANT(&res);   /* 复制 BSTR / AddRef 对象，所有权留在 res 上 */
    VariantClear(&res);
    /* oleaut32 造的 Decimal 这一族自带标签(b1093 实测: VarDec* 那一族**不写**，而
     * VarAdd 这一族**写**)，但标签只许有一个写者 —— 再补一次是幂等的。 */
    vb6_DecSetTag(out);
    return out;
}

vb6_VARIANT vb6_VarAddV(vb6_VARIANT a, vb6_VARIANT b) { return vb6_VarArith(0, a, b); }
vb6_VARIANT vb6_VarSubV(vb6_VARIANT a, vb6_VARIANT b) { return vb6_VarArith(1, a, b); }
vb6_VARIANT vb6_VarMulV(vb6_VARIANT a, vb6_VARIANT b) { return vb6_VarArith(2, a, b); }
vb6_VARIANT vb6_VarDivV(vb6_VARIANT a, vb6_VARIANT b) { return vb6_VarArith(3, a, b); }

/* C30-10 第四十五刀 / 第五十三刀: 一元 `-` 打在 Variant 上。
   口径 = 用户真 VB6 采集器 U 的 A 段读数（逐档）:
     -CByte(5)      → 2/Integer -5      -CInt(5)   → 2/Integer -5
     -CLng(70000)   → 3/Long            -CSng(1.5) → 4/Single
     -CDbl(1.7)     → 5/Double          -CCur(2.5) → 6/Currency
     -CBool(True)   → 2/Integer 1       -CDate(#1/2/2000#) → 7/Date
     -Empty         → 2/Integer 0       -Null      → 1/Null
     -"5"           → 5/Double -5       -"x"       → 错误 13
     -(-32768)(Integer) → 2/Integer -32768（回绕，不报 6）
   即**子类型保持**（与二元那四个不同：它们要升格，这里不要）。
   Byte/Boolean/Empty 走 Integer 是 VB6 的读法（U01/U07/U09）而不是 Byte/Boolean 本身。 */
vb6_VARIANT vb6_VarNegV(vb6_VARIANT a) {
    if (a.vt == vb6_vtEmpty) return vb6_VariantInt(0);
    switch (a.vt) {
    case vb6_vtNull:  return vb6_VariantNull();
    case vb6_vtByte:  return vb6_VariantInt((int16_t)(-(int32_t)a.bVal));
    case vb6_vtInteger:
        /* U14: Integer 的 -32768 取负仍然答 Integer -32768（回绕），不报溢出 */
        return vb6_VariantInt((int16_t)(-(int32_t)a.iVal));
    case vb6_vtLong:
        if (a.lVal == INT32_MIN) { vb6_ErrRaiseNumber(6); return vb6_VariantEmpty(); }
        return vb6_VariantLong(-a.lVal);
    case vb6_vtSingle: return vb6_VariantSingle(-a.fltVal);
    case vb6_vtDouble: return vb6_VariantDouble(-a.dblVal);
    case vb6_vtCurrency: return vb6_VariantCur(-vb6_CurrencyUnscale(a.cyVal));
    case vb6_vtBoolean: return vb6_VariantInt((int16_t)(a.boolVal ? 1 : 0));
    case vb6_vtDate: return vb6_VariantDate(-a.dblVal);
    case vb6_vtBSTR:
        /* U11/U12: 数字串按 Double 取负；非数字串才是错误 13 */
        if (a.bstrVal && vb6_IsNumericText(a.bstrVal))
            return vb6_VariantDouble(-vb6_VariantToDouble(a));
        vb6_ErrRaiseNumber(13);
        return vb6_VariantEmpty();
    default: break;
    }
    /* 其余标量档 (LongLong/Decimal/SByte/UInteger) 按数值取负（问权威换算
       vb6_VariantToDouble，不是自己再抄一张按档表）；与 VB6 的「先按数值读再取负」一致，
       子类型不保的那几档另开一刀（census 的 I8/Decimal/SByte/UInteger 四条豁免写的即这一句）。 */
    return vb6_VariantDouble(-vb6_VariantToDouble(a));
}

/* C30-10 第五十三刀: 一元 `Not` 打在 Variant 上。
   真 VB6 采集器 U 的 C 段读数:
     Not CBool(True)  → 11/Boolean False   Not CBool(False) → 11/Boolean True   （Boolean 是**逻辑非**）
     Not CByte(200)   → 17/Byte 55         Not CInt(5)      → 2/Integer -6     （整型是**位非**，且保档）
     Not CLng(70000)  → 3/Long -70001
     Not CSng(1.5)    → 3/Long -3          Not CDbl(1.7) → 3/Long -3
     Not CCur(2.5)    → 3/Long -3          Not CDate(#1/2/2000#) → 3/Long -36528
     Not Empty        → 2/Integer -1       Not Null     → 1/Null
     Not "5"          → 3/Long -6
   浮点/货币/日期先按 VB6 的 CLng（银行家舍入：1.5→2、1.7→2、2.5→2）取整再位非，得 Long。 */
vb6_VARIANT vb6_VarNotV(vb6_VARIANT a) {
    if (a.vt == vb6_vtEmpty) return vb6_VariantInt(-1);
    switch (a.vt) {
    case vb6_vtNull:    return vb6_VariantNull();
    case vb6_vtBoolean: return vb6_VariantBool((int16_t)(a.boolVal ? 0 : -1));
    case vb6_vtByte:    return vb6_VariantByte((uint8_t)(~(uint32_t)a.bVal & 0xFFu));
    case vb6_vtInteger: return vb6_VariantInt((int16_t)(~(int32_t)a.iVal));
    case vb6_vtLong:    return vb6_VariantLong(~a.lVal);
    case vb6_vtSingle:  return vb6_VariantLong(~vb6_CLng((double)a.fltVal));
    case vb6_vtDouble:  return vb6_VariantLong(~vb6_CLng(a.dblVal));
    case vb6_vtCurrency: return vb6_VariantLong(~vb6_CLng(vb6_CurrencyUnscale(a.cyVal)));
    case vb6_vtDate:    return vb6_VariantLong(~vb6_CLng(a.dblVal));
    case vb6_vtBSTR:
        if (a.bstrVal && vb6_IsNumericText(a.bstrVal))
            return vb6_VariantLong(~vb6_CLng(vb6_VariantToDouble(a)));
        vb6_ErrRaiseNumber(13);
        return vb6_VariantEmpty();
    default: break;
    }
    return vb6_VariantLong(~vb6_CLng(vb6_VariantToDouble(a)));
}


/* C30-11 第六十五刀: 比较符的 Null 传播。
   读数 .temp/null/oracle_ops.vbs（真引擎）: O5..O10 —— `= <> < > <= >=` 只要
   任一侧是 Null，结果就是 **Null**（包括 Null = Null），不是 False/True。
   本站吃的是“已经算好的布尔结果 + 两条槽”，槽是 Null 就整枚折成 Null：
   这样比较本身的发码不必改（它照旧算 bool），只在**变体上下文**（装箱站/
   实参站）把它换成这一枚。VB6 True 是 -1，cond 非零统一收成 -1。 */
vb6_VARIANT vb6_VCmpNullV(vb6_VARIANT* a, vb6_VARIANT* b, int32_t cond) {
    if ((a && a->vt == vb6_vtNull) || (b && b->vt == vb6_vtNull))
        return vb6_VariantNull();
    return vb6_VariantBool((int16_t)(cond ? -1 : 0));
}

/* §11.254 (第二百七十二刀): 比较站吃「**Variant 调用结果**当操作数」那一形。
   真机读数 .temp/k254p P277: `(Trim(Null) = "")` / `(Trim(Null) <> "")` /
   `(UCase(Null) > "A")` 全是 **Null/0**（C1/C2/C6），`(x = Trim(Null))` 也是 Null（C4）。
   `vb6_VCmpNullV` 只能吃**槽地址**（`&x`），调用结果没有槽可指，于是那一形把
   `vb6_TrimV(...)` 折成空串再比 ⇒ 交 True/False。

   按值交进来的那一枚由本函数**接管**（它自己 Clear）：V 出口交回的是新造的
   Variant（可能带 BSTR），调用方后续也不会再用它，不在这里放就是每比一次漏一条串。 */
static int32_t vcmpTakeNull254(vb6_VARIANT* v) {
    int32_t isNull = (v->vt == vb6_vtNull) ? 1 : 0;
    vb6_VariantClear(v);
    return isNull;
}

vb6_VARIANT vb6_VCmpNullVVal(vb6_VARIANT a, int32_t cond) {
    if (vcmpTakeNull254(&a)) return vb6_VariantNull();
    return vb6_VariantBool((int16_t)(cond ? -1 : 0));
}

vb6_VARIANT vb6_VCmpNullVSlotVal(vb6_VARIANT* a, vb6_VARIANT b, int32_t cond) {
    int32_t isNullB = vcmpTakeNull254(&b);
    if ((a && a->vt == vb6_vtNull) || isNullB) return vb6_VariantNull();
    return vb6_VariantBool((int16_t)(cond ? -1 : 0));
}

vb6_VARIANT vb6_VCmpNullVVal2(vb6_VARIANT a, vb6_VARIANT b, int32_t cond) {
    int32_t isNullA = vcmpTakeNull254(&a);
    int32_t isNullB = vcmpTakeNull254(&b);
    if (isNullA || isNullB) return vb6_VariantNull();
    return vb6_VariantBool((int16_t)(cond ? -1 : 0));
}

/* C30-11 第六十六刀: `&` 的**双 Null 折叠**。
   读数 .temp/null/oracle_ops3.vbs（真引擎）: R1/R2 —— Null & Null 是 **Null**（TypeName 也答 Null）；
   但 R4..R6、R10、R12 说明只有**两侧同时**是 Null 才折，任一侧不是（含 Empty、"x"、数字）
   就把 Null 当空串拼。R3: CStr(Null & Null) = 94（那是 Null 进 CStr 那一站）。
   两侧的 BSTR 已由调用方造好（它们是各自槽的 CStr），这里只管“折不折”与所有权：
   折 Null 时两个串都要放，不折时交给 ConcatFree（它自己会放掉左操作数）。 */
vb6_VARIANT vb6_VarConcatNullV(vb6_VARIANT* a, vb6_VARIANT* b, BSTR sa, BSTR sb) {
    if (a && b && a->vt == vb6_vtNull && b->vt == vb6_vtNull) {
        vb6_BSTR_Free(sa);
        vb6_BSTR_Free(sb);
        return vb6_VariantNull();
    }
    /* 两侧实参都由本函数接管（无条件）：vb6_BSTR_ConcatFree 只放左操作数，
       所以右操作数要自己放 —— 不放就是非 Null 路上的漏。 */
    {
        BSTR result = vb6_BSTR_Concat(sa, sb);
        vb6_BSTR_Free(sa);
        vb6_BSTR_Free(sb);
        return vb6_VariantString(result);
    }
}

/* C30-11 第六十九刀: 拼接链的 Null 折叠（`Null & Null & Null`）。
   读数（真实 VB6 IDE，用户 2026-11-19，tests/vb6probe/NullFamilyProbe.bas）：
     G1  Null & Null & Null & Null      = Null
     G3  (Null & Null) & (Null & Null)  = Null
     G2  Null & Null & 1                = "1" (String)
     G4  Null & Null & "b" & Null       = "b" (String)
     G5  "" & Null & "" & Null          = ""  (String)
     G6  Null & Empty                   = ""  (String)
   即：`&` 仍是左结合二叉树，**只在某个节点两侧同时为 Null 时**该节点折 Null；
   折出来的 Null 再当左操作数继续往上走 —— 与上面两槽版完全同一个规则，
   差别只在“操作数可以是一枚已折好的 Null”而不只是变量槽。
   为什么另开一枚：两槽版收的是 `vb6_VARIANT*`，而链上的操作数是**内层守卫调用的
   返回值**（右值），拿不到地址。取址就得先落一个临时，而那枚临时里带的 BSTR
   没人放（漏）。改成整枚接收 + 自己造串，所有权只在函数内部走一趟。 */
vb6_VARIANT vb6_VarConcatNullVV(vb6_VARIANT a, vb6_VARIANT b) {
    if (a.vt == vb6_vtNull && b.vt == vb6_vtNull) return vb6_VariantNull();
    {
        BSTR sa = vb6_CStr(a);
        BSTR sb = vb6_CStr(b);
        BSTR r = vb6_BSTR_Concat(sa, sb);
        vb6_BSTR_Free(sa);
        vb6_BSTR_Free(sb);
        return vb6_VariantString(r);
    }
}

/* C30-11 第六十七刀: `Or`/`And` 的 Null 真值表。
   读数：.temp/null/oracle_logic.vbs（VBScript）+ **真实 VB6 IDE 实测（用户，2026-11-19）**
     Null Or True  = True      Null Or False  = Null     True Or Null  = True   False Or Null = Null
     Null And False = False    Null And True  = Null     False And Null = False True And Null = Null
     Null Or Null  = Null      Null And Null  = Null
     **Null Or 5 = Integer 5**  **Null And 0 = Integer 0**（VB6 IDE 实测；VBScript 同）
     Null Or 0 = Null          Null And 5 = Null
   统一规则（两侧对得上，且比文档那两行更宽）:
     Or  : 另一侧非零 ⇒ **结果就是那一侧的值**；另一侧零 ⇒ Null
     And : 另一侧零   ⇒ **结果就是那一侧的值（0）**；另一侧非零 ⇒ Null
   即“决定性那一侧辐到结果”：“Or 的另一侧非零”和“And 的另一侧为零”分别是两种确定情形，
   其余（含两侧都 Null）一律 Null。
   ⚠ 求值顺序：只传**槽地址**，VariantToLong 在函数里惰性算 —— 作为实参先算会先报 94。
   ⚠ 类型：结果按“另一侧”的档给（布尔侧答 Boolean，否则 Long），不动。

   C30-11 第六十八刀：同一枚出口再收 `Xor`(2)/`Eqv`(3)/`Imp`(4)。
   读数（真实 VB6 IDE，用户 2026-11-19，tests/vb6probe/NullOpsProbe.bas）：
     X1..X7  Xor：任一侧 Null ⇒ **Null**，err 0（含 Null Xor 5、5 Xor Null）
     E1..E8  Eqv：任一侧 Null ⇒ **Null**，err 0
     I1  Null Imp True  = True（Boolean）      I4  Null Imp 5     = 5（Integer）
     I2  Null Imp False = Null                 I3  Null Imp 0     = Null
     I7  False Imp Null = True（Boolean）      I6  True Imp Null  = Null
     I8  5 Imp Null     = **-6（Integer）**     I5  Null Imp Null  = Null
   Imp 这三条只有一种解释：`x Imp y` 就是 `(Not x) Or y`，Not 传播 Null，再走本表的 Or 规则 ——
     x Null ⇒ 结果 = `Null Or y` =（y 非零则 y，否则 Null）
     y Null ⇒ 结果 = `(~x) Or Null` =（~x 非零则 ~x，否则 Null；~5 = -6、~(-1) = 0、~0 = -1）
   结果档同样跟“值那一侧”走（x 是 Boolean ⇒ Not x 仍是 Boolean）。 */
vb6_VARIANT vb6_VarLogicNullV(int32_t op, vb6_VARIANT* a, vb6_VARIANT* b,
                              int32_t litBits, int32_t mask, int32_t litType) {
    const int aIsSlot = (mask & 1) != 0;
    const int bIsSlot = (mask & 2) != 0;
    const int aNull = aIsSlot && a && a->vt == vb6_vtNull;
    const int bNull = bIsSlot && b && b->vt == vb6_vtNull;
    const int isXor = (op == 2);
    const int isEqv = (op == 3);
    const int isImp = (op == 4);
    if (aNull || bNull) {
        /* Xor / Eqv：只有“任一侧 Null ⇒ Null”这一条，不看另一侧的值 */
        if (isXor || isEqv) return vb6_VariantNull();
        if (aNull && bNull) return vb6_VariantNull();
        {
            /* 哪一侧是“另一侧”（非 Null 那一侧）。注意非槽侧就是字面量（已知）。 */
            vb6_VARIANT* otherSlot = aNull ? (bIsSlot ? b : 0) : (aIsSlot ? a : 0);
            const int32_t other = otherSlot ? vb6_VariantToLong(*otherSlot) : litBits;
            const int otherIsBool = otherSlot ? (otherSlot->vt == vb6_vtBoolean)
                                              : (litType == 1);
            const int otherIsInt = otherSlot ? (otherSlot->vt == vb6_vtInteger)
                                             : (litType == 2);
            if (isImp) {
                if (aNull) {
                    /* x 未知 ⇒ Not x 也是 Null ⇒ 只剩 `Null Or y`：y 决定 */
                    if (other != 0)
                        return otherIsBool ? vb6_VariantBool((int16_t)other)
                             : otherIsInt  ? vb6_VariantInt((int16_t)other)
                                           : vb6_VariantLong(other);
                    return vb6_VariantNull();
                }
                /* y 未知 ⇒ `(~x) Or Null`：~x 非零就辐出去，零才 Null */
                {
                    const int32_t n = ~other;
                    if (n != 0)
                        return otherIsBool ? vb6_VariantBool((int16_t)n)
                             : otherIsInt  ? vb6_VariantInt((int16_t)n)
                                           : vb6_VariantLong(n);
                    return vb6_VariantNull();
                }
            }
            if (op == 0) {
                if (other != 0) {
                    if (otherIsBool) return vb6_VariantBool((int16_t)-1);
                    if (otherIsInt) return vb6_VariantInt((int16_t)other);
                    return vb6_VariantLong(other);
                }
            } else {
                if (other == 0) {
                    if (otherIsBool) return vb6_VariantBool((int16_t)0);
                    if (otherIsInt) return vb6_VariantInt((int16_t)0);
                    return vb6_VariantLong(0);
                }
            }
            return vb6_VariantNull();
        }
    }
    {
        const int32_t av = aIsSlot ? vb6_VariantToLong(*a) : litBits;
        const int32_t bv = bIsSlot ? vb6_VariantToLong(*b) : litBits;
        if (isXor) return vb6_VariantLong(av ^ bv);
        if (isEqv) return vb6_VariantLong(~(av ^ bv));
        if (isImp) return vb6_VariantLong((~av) | bv);
        return vb6_VariantLong(op == 1 ? (av & bv) : (av | bv));
    }
}

/* §11.257 (第二百七十五刀): 三值逻辑的**按值**入口 —— `(Trim(Null) = "") Or True` /
   `Null And True` 这一族，操作数没有槽可指。真机 P283 读数（VB6Mini）：
     G1 (Trim(Null)="") Or True   = True      G2 …Or False  = Null
     G3 …And True = Null                      G4 …And False = False
     G5 …Xor True = Null                      G6 …Xor False = Null
     G8 Null Or True = True                   G9 Null And True = Null
   1) Null 那一半**不在这里重写**：直接把两侧当槽（by-value 的也交地址）
      派给 vb6_VarLogicNullV —— 真值表只有一份主人。
   2) 两侧都不是 Null 时补一条：**结果档跟操作数走**（两侧 Boolean ⇒ Boolean,
      两侧 Integer ⇒ Integer, 其余 Long）。旧路一律 Long，于是
      `r = (Trim(Null)="") Or True` 装成 Long -1、打出来是 "-1" 而真机是 "True"。
   ⚠ 两枚实参**只读**：调用方传进来的可能是槽的浅拷贝（BSTR 仍归槽主），
      这一层一个都不许 Clear。 */
vb6_VARIANT vb6_VarLogicNullVB(int32_t op, vb6_VARIANT a, vb6_VARIANT b) {
    /* 两枚实参都是**按值**交进来的变体（比较结果 / 装箱过的字面量 / 槽的浅拷贝）——
       本函数一个都不清（BSTR 仍归原主）。两个形参都是变体 ⇒ 发码侧不必再造
       「占位空盒」（副作用那一形在发码 census 里会变成可疑词）。 */
    if (a.vt == vb6_vtNull || b.vt == vb6_vtNull) {
        /* Null 那一半仍只由同表那枚办（真值表只有一份主人）；它只读形参。 */
        return vb6_VarLogicNullV(op, &a, &b, 0, 3, 0);
    }
    {
        const int32_t av = vb6_VariantToLong(a);
        const int32_t bv = vb6_VariantToLong(b);
        int32_t r;
        switch (op) {
            case 2:  r = av ^ bv; break;
            case 3:  r = ~(av ^ bv); break;
            case 4:  r = (~av) | bv; break;
            case 1:  r = av & bv; break;
            default: r = av | bv; break;
        }
        /* 结果档跟操作数走（真机 P283: `(Trim(Null)="") Or True` 交回 Boolean True）。 */
        if (a.vt == vb6_vtBoolean && b.vt == vb6_vtBoolean) return vb6_VariantBool((int16_t)r);
        if (a.vt == vb6_vtInteger && b.vt == vb6_vtInteger) return vb6_VariantInt((int16_t)r);
        return vb6_VariantLong(r);
    }
}

/* Fix 084f: Variant数组嵌套索引按值版本 (见 vb6rtl.h 说明) */
vb6_VARIANT vb6_VariantArrayGetVal(vb6_VARIANT v, int32_t index) {
    return vb6_VariantArrayGet(&v, index);
}

/* Fix 158f: Variant数组元素的取址 (见 vb6rtl_variant.h 说明) */
vb6_VARIANT* vb6_VariantArrayElemPtr(vb6_VARIANT* v, int32_t index) {
    if (!v || !(v->vt & vb6_vtArray) || !v->parray) return NULL;
    vb6_SafeArray1D* arr = v->parray;
    if (index < arr->lBound || index > arr->uBound) return NULL;
    if (arr->elemType != vb6_sa_variant) return NULL;
    return &((vb6_VARIANT*)arr->data)[index - arr->lBound];
}

/* 账 #305 §B150: 上面那一枚的多维版 —— 发码侧「整枚元素引用交址」的两路 (As Any ByRef
   实参 / VarPtr) 以前按老前缀比文本, 本刀新那枚名不认就静默退化成临时盒 (写不回填)
   或 C2440。参数形态与 vb6_VariantArrayGetND 同形, 所以发码侧只换函数名。
   越界交回错误 9 (唯一那枚 vb6_SaNdElemPtr, 账 #209 那一族的口径); 非 Variant 数组槽
   交 NULL, 与上面一维那条同形。 */
vb6_VARIANT* vb6_VariantArrayElemPtrND(vb6_VARIANT* v, int32_t rank, ...) {
    if (!v || !(v->vt & vb6_vtArray) || !v->parray || rank < 1 || rank > 16) return NULL;
    vb6_SafeArrayND* nd = (vb6_SafeArrayND*)v->parray;
    if (nd->elemType != vb6_sa_variant) return NULL;
    int32_t idx[16];
    va_list ap;
    va_start(ap, rank);
    for (int32_t d = 0; d < rank; d++) idx[d] = va_arg(ap, int32_t);
    va_end(ap);
    if (nd->cDims < 1 || nd->cDims > 16) return vb6_VariantArrayElemPtr(v, idx[0]);
    int32_t es = vb6_SaElemSize(nd->elemType);
    if (es <= 0 || !nd->data) { vb6_SaNdElemFail(nd, idx, rank); }
    return (vb6_VARIANT*)vb6_SaNdElemPtr(nd, rank, idx, es);
}

// 账 #305 §B150 (第四十刀): 「这枚槽里的数组第 off 格是什么档」以前只写在
// vb6_VariantArrayGet 的函数体里, 而同一枚槽的**多维**读根本没进过这一问 ——
// 发码侧把 v(1,2) 发成 vb6_VariantArrayGet(&v, 1), 第二个下标整块丢掉 (实测读回空),
// 可同一份产物里 UBound(v, 2) 却按 ND 问 ⇒ 同一个"这枚槽是几维"的决定说了两遍、漏了一遍。
// 现在档位表提出来只有一份, 一维与多维都从它出来; 多维的下标检查走那唯一一枚
// vb6_SaNdElemPtr (越界/NULL 一律抛 9, 与账 #209 那一族同口径)。
static vb6_VARIANT vb6_VariantElemFromSlotData(void* data, int32_t off, vb6_safearray_elemtype t) {
    vb6_VARIANT result;
    memset(&result, 0, sizeof(result));
    result.vt = vb6_vtEmpty;
    switch (t) {
        case vb6_sa_long:
            result.vt = vb6_vtLong;
            result.lVal = ((int32_t*)data)[off];
            break;
        case vb6_sa_int:
            result.vt = vb6_vtInteger;
            result.iVal = ((int16_t*)data)[off];
            break;
        case vb6_sa_double:
            result.vt = vb6_vtDouble;
            result.dblVal = ((double*)data)[off];
            break;
        case vb6_sa_date:              /* 账 §11.181: 日期元素的标签是 VT_DATE, 载体仍是 double */
            result.vt = vb6_vtDate;
            result.dblVal = ((double*)data)[off];
            break;
        case vb6_sa_single:
            result.vt = vb6_vtDouble; /* VB6 Single -> Double promotion */
            result.dblVal = (double)((float*)data)[off];
            break;
        case vb6_sa_bstr:
            result.vt = vb6_vtBSTR;
            result.bstrVal = ((BSTR*)data)[off];
            break;
        case vb6_sa_bool:
            result.vt = vb6_vtBoolean;
            result.boolVal = ((int16_t*)data)[off];
            break;
        case vb6_sa_byte:
            result.vt = vb6_vtInteger; /* VB6 Byte -> Integer promotion */
            result.iVal = (int16_t)((uint8_t*)data)[off];
            break;
        case vb6_sa_variant:
            result = ((vb6_VARIANT*)data)[off];
            break;
        case vb6_sa_ptr:
            result.vt = vb6_vtLong; /* object pointer as Long */
            result.lVal = (int32_t)(intptr_t)((void**)data)[off];
            break;
        case vb6_sa_currency:
            /* §11.178 (第一百九十五刀): 元素读回真 Currency 档。改前这里把
               `值×10000` 的 int64 **截断成 Long** ⇒ `r(0)` 对 Currency() 数组答
               12346（真机 1.2346, .temp/k195p/P227.bas 的 X4）。写侧本刀要盯回读，
               所以这一格必须同刀补齐，否则夹具只能整格不钉。 */
            result.vt = vb6_vtCurrency;
            result.cyVal = ((int64_t*)data)[off];
            break;
        default:
            result.vt = vb6_vtEmpty;
            break;
    }
    return result;
}

/* 第一百九十四刀 (§11.177): 一维 Variant 下标的错误档。
   改前三个出口对「槽不是数组」「数组没分配」「下标越界」一律**静默交回 Empty /
   静默丢弃」，于是 `.temp/k194p/P223.bas` 的 A1–A5 / A7 / A8 / A12 / A13 八格全是
   「不报错」，而真机逐格报 13 / 13 / 13 / 13 / 13 / 9 / 9 / 13 / 9：
     非数组槽（Empty / Long / Null / String / Boolean 都算）→ 13
     数组没分配（parray 为空）→ 9
     下标越界（上、下同）→ 9
   13 与 9 的分界是**槽本身是不是数组**，与下标无关；写侧（Set）同形。
   地址侧（vb6_VariantArrayElemPtr）本刀不动 —— 那一档交 NULL 给发码侧，
   语义另记（见 §11.177 第五节）。 */
static void vb6_VariantArrayRaiseNotArray(void) { vb6_ErrRaiseNumber(13); }
static void vb6_VariantArrayRaiseUnalloc(void)  { vb6_ErrRaiseNumber(9); }
static void vb6_VariantArrayRaiseOOB(void)     { vb6_ErrRaiseNumber(9); }

/* Variant数组索引: 从持有SafeArray的Variant中取/设元素 */
vb6_VARIANT vb6_VariantArrayGet(vb6_VARIANT* v, int32_t index) {
    vb6_VARIANT result;
    memset(&result, 0, sizeof(result));
    result.vt = vb6_vtEmpty;
    if (!v) return result;                       /* 只有 NULL 槽才留静默: 发码侧不会这么发 */
    if (!(v->vt & vb6_vtArray)) { vb6_VariantArrayRaiseNotArray(); return result; }
    /* 富贵竹 FIX-011 惰性兜底 (账 #610 第341刀): 槽里挂的其实是**真 SAFEARRAY**
     * (vt 出参写了 oleaut32 自家布局) 而不是 C3 描述符 —— 走收尾函数
     * vb6_ComVariantOuts 的调用点早已归一化, 这里兜住没走那条路站点:
     * 不归一化就会把真 SAFEARRAY 当描述符读 (魔数位当字段 = 垃圾下界)。 */
    if (vb6_SlotHasRealSafeArray(v)) vb6_VariantNormalizeComSlot(v);
    /* 账 §11.271 (PD 冒烟刀): 未分配数组的**占位描述符** (cDims==0, 见 vb6rtl_array.c 的
       vb6_SaUninitPlaceholder) 与 parray==NULL 同口径: 读一格报 9。占位描述符的
       lBound/uBound/data 全为 0, 旧判据只问 NULL 就会把 r(0) 读成「界内」 ⇒ 静默答 Empty,
       而真机 `Dim a(): r = a: ? r(0)` 是 **9** (tests/b202_variant_subscript 的 V10)。 */
    if (!v->parray || v->parray->cDims == 0) { vb6_VariantArrayRaiseUnalloc(); return result; }
    vb6_SafeArray1D* arr = v->parray;
    if (index < arr->lBound || index > arr->uBound) { vb6_VariantArrayRaiseOOB(); return result; }
    return vb6_VariantElemFromSlotData(arr->data, index - arr->lBound, arr->elemType);
}

/* 账 #305 §B150: 晚绑定槽的**多维**元素读。形参表 = (槽, 秩数, 秩数个 int32_t 下标)。
   非数组槽 / 秩数非法交 Empty (与上面一维那一条同形, 越界则由 ND 权威抛 9 —— 那一档
   与一维不一致的旧口径另记在账里, 本刀不去改既有的一维语义)。 */
vb6_VARIANT vb6_VariantArrayGetND(vb6_VARIANT* v, int32_t rank, ...) {
    vb6_VARIANT result;
    memset(&result, 0, sizeof(result));
    result.vt = vb6_vtEmpty;
    if (!v) return result;
    if (!(v->vt & vb6_vtArray)) { vb6_VariantArrayRaiseNotArray(); return result; }
    if (rank < 1 || rank > 16) { vb6_VariantArrayRaiseNotArray(); return result; }
    /* 富贵竹 FIX-011 惰性兜底: 与一维那条同口径 (真 SAFEARRAY 先归一化再读)。 */
    if (vb6_SlotHasRealSafeArray(v)) vb6_VariantNormalizeComSlot(v);
    if (!v->parray || v->parray->cDims == 0) { vb6_VariantArrayRaiseUnalloc(); return result; }
    vb6_SafeArrayND* nd = (vb6_SafeArrayND*)v->parray;
    int32_t idx[16];
    va_list ap;
    va_start(ap, rank);
    for (int32_t d = 0; d < rank; d++) idx[d] = va_arg(ap, int32_t);
    va_end(ap);
    /* 兜底: 槽里其实挂着一枚 1D 描述符 (自家把多维折成一维那一族, 见 §B90 / §B151) ——
     * 1D 描述符的首字段是魔数 0x5A1D = 23069, 落不进 1..16, 所以这一问就认得出来。
     * 这种槽改前读的是第一个下标 (VBFlexGridDemo 的 ArrRows(iCol, iRow) 实测就是这个形,
     * 见 .build/b1274_emit_new.txt 那一行), 所以这里退回**同一枚一维出口**: 修的是真 2-D,
     * 不把已经在跑的写法换成错误 9。折叠本身是 §B151, 不在本格。 */
    if (nd->cDims < 1 || nd->cDims > 16) return vb6_VariantArrayGet(v, idx[0]);
    int32_t es = (nd->elemType == vb6_sa_udt) ? nd->elemSize : vb6_SaElemSize(nd->elemType);
    if (es <= 0 || !nd->data) { vb6_SaNdElemFail(nd, idx, rank); }
    void* p = vb6_SaNdElemPtr(nd, rank, idx, es);   /* 唯一一枚带上下界检查的 ND 落点 */
    int32_t off = (int32_t)(((char*)p - (char*)nd->data) / es);
    return vb6_VariantElemFromSlotData(nd->data, off, nd->elemType);
}

/* 同上, 写侧: (槽, 秩数, 秩数个 int32_t 下标, 末尾一枚 vb6_VARIANT 值) —— 这个顺序是**故意**
   与 vb6_VariantArraySet(v, index, val) 同形, 发码侧那两处「Get 改 Set」的改写只换函数名、
   把装箱后的值追加在末尾, 不必再拼一次参数。 */
void vb6_VariantArraySetND(vb6_VARIANT* v, int32_t rank, ...) {
    if (!v) return;
    if (!(v->vt & vb6_vtArray)) { vb6_VariantArrayRaiseNotArray(); return; }
    if (!v->parray || v->parray->cDims == 0) { vb6_VariantArrayRaiseUnalloc(); return; }
    if (rank < 1 || rank > 16) { vb6_VariantArrayRaiseNotArray(); return; }
    vb6_SafeArrayND* nd = (vb6_SafeArrayND*)v->parray;
    if (nd->elemType != vb6_sa_variant) return;   /* 与一维那条同口径: 只有 Variant 数组可写 */
    int32_t idx[16];
    va_list ap;
    va_start(ap, rank);
    for (int32_t d = 0; d < rank; d++) idx[d] = va_arg(ap, int32_t);
    vb6_VARIANT val = va_arg(ap, vb6_VARIANT);
    va_end(ap);
    if (nd->cDims < 1 || nd->cDims > 16) {
        /* 同一枚兜底: 一维描述符按第一个下标写回, 与改前一维那条形 */
        vb6_VariantArraySet(v, idx[0], val);
        return;
    }
    int32_t es = vb6_SaElemSize(nd->elemType);
    if (es <= 0 || !nd->data) { vb6_SaNdElemFail(nd, idx, rank); }
    vb6_VARIANT* slot = (vb6_VARIANT*)vb6_SaNdElemPtr(nd, rank, idx, es);
    /* 接管语义 (rev16 那一课): Clear + 浅拷贝会让槽与借来的 Variant 共用同一只 BSTR。 */
    vb6_VariantAssign(slot, val);
}

void vb6_VariantArraySet(vb6_VARIANT* v, int32_t index, vb6_VARIANT val) {
    if (!v) return;
    if (!(v->vt & vb6_vtArray)) { vb6_VariantArrayRaiseNotArray(); return; }
    if (!v->parray || v->parray->cDims == 0) { vb6_VariantArrayRaiseUnalloc(); return; }
    vb6_SafeArray1D* arr = v->parray;
    if (index < arr->lBound || index > arr->uBound) { vb6_VariantArrayRaiseOOB(); return; }
    int32_t off = index - arr->lBound;
    if (arr->elemType == vb6_sa_variant) {
        vb6_VARIANT* slot = &((vb6_VARIANT*)arr->data)[off];
        /* Fix <vbeclipse> rev16: 原先 `vb6_VariantClear(slot); *slot = val;` 是
           Clear + **浅拷贝** —— val 若是从别处借来的 Variant (ByRef 实参/数组元素),
           槽就与它共用同一只 BSTR, 宿主一 Clear 槽即悬垂。改走"接管"语义。 */
        vb6_VariantAssign(slot, val);
        return;
    }
    /* §11.178 (第一百九十五刀): **有类型**数组元素的写侧。改前这一支整段不存在 ——
       `r(0) = 99` 对 Variant 里的 Long() 数组什么都没发生 (静默丢弃)。
       真机读数 (.temp/k195p/P226.bas / P227.bas) 是「按元素档转换后写进去」:
         Long()   ← 99 / "42" / 1.9(→2)        err 0    源数组不受影响 (槽里是副本)
         String() ← 77(→"77") / "new"          err 0    ← Null 是 94
         Boolean()← 2(→True)                    err 0
         Double() ← 3                           err 0
         Currency()← 1.23456 (→1.2346)          err 0
         Byte()   ← 300  ⇒ err 6, 元素不变；Integer() ← 40000 ⇒ err 6
         Long()   ← Null ⇒ 94 / ← "abc" ⇒ 13，两种都不写目标
       转换与溢出判定全部复用 CLng/CInt/CByte/CBool/CDbl/CSng/CCur 那一族 (`*V` 内联):
       Null→94、Empty→0、四舍五入、越界 6 都是它们已有的口径，本刀不写第二遍。
       转换先于存储 ⇒ 报错时目标元素自然不动（与真机 X1/X3/X5/X7/X8 同形）。 */
    switch (arr->elemType) {
        case vb6_sa_long:   ((int32_t*)arr->data)[off] = vb6_CLngV(val); break;
        case vb6_sa_int:    ((int16_t*)arr->data)[off] = vb6_CIntV(val); break;
        case vb6_sa_byte:   ((uint8_t*)arr->data)[off] = vb6_CByteV(val); break;
        case vb6_sa_bool:   ((int16_t*)arr->data)[off] = vb6_CBoolV(val); break;
        case vb6_sa_double: ((double*)arr->data)[off] = vb6_CDblV(val); break;
        /* 账 §11.181: 写日期元素走 CDate 那一档 —— 文本按日期解析 (真机 S2: "2021-03-04" → 44259) */
        case vb6_sa_date:   ((double*)arr->data)[off] = vb6_CDate(val); break;
        case vb6_sa_single: ((float*)arr->data)[off] = (float)vb6_CSngV(val); break;
        case vb6_sa_currency:
            ((int64_t*)arr->data)[off] = vb6_CurrencyScale(vb6_CCurV(val));
            break;
        case vb6_sa_bstr: {
            /* Null ⇒ 94（真机 X7：元素保持原值、不写空串）—— 走严格站 vb6_CStrStrict，
               不用宽松的 vb6_CStr（后者是 `&` / Debug.Print 那一路的口径）。 */
            BSTR nb = vb6_CStrStrict(val);
            BSTR* p = &((BSTR*)arr->data)[off];
            BSTR old = *p;
            *p = nb;
            if (old) SysFreeString(old);
            break;
        }
        default:
            /* ptr / udt 两档不在本刀量过的范围内，保持原样不动（见 §11.178 第五节）。 */
            break;
    }
}

// ============================================================
// Fix <vbeclipse> (2026-10-06): LoadRes* 实装 — .res 资源段加载。
// 此前三个都是空桩返 empty Variant; 实际上用户 .res (VBP 的 ResFile32) 早在
// P23-03 就随链接进了 exe (driver_link.cpp "Pass user .res file to linker"),
// 运行期 FindResource/LoadResource 直读即可, 一直缺的只是这一层。
// 形参口径: VB6 里三个函数的实参本就是 Variant —— LoadResString(101) 数字 id、
// LoadResData("BIN1","CUSTOM") 字符串名都合法, 故形参统一 vb6_VARIANT, 调用侧
// 由 cgen 的 vb6_VariantFromValue 包装。资源找不到按 VB6 抛错误 326。
// ============================================================

// 实参解包: VT_BSTR → 资源名 (按名查找); 其余数值 → MAKEINTRESOURCEW。
static const wchar_t* vb6_ResNameOf(const vb6_VARIANT* v) {
    if (v && (vb6_vartype)v->vt == VT_BSTR && v->bstrVal) return v->bstrVal;
    return NULL;
}

// 实参解包: 数值档 (I2/I4/UI1/BYTE); BSTR 走 _wtoi 兜底 ("101" 形的字符串 id)。
static int32_t vb6_ResIdOf(const vb6_VARIANT* v) {
    if (!v) return 0;
    switch ((vb6_vartype)v->vt) {
        case (vb6_vartype)VT_I2:  return v->iVal;
        case (vb6_vartype)VT_I4:  return v->lVal;
        case (vb6_vartype)VT_INT: return v->lVal;
        case (vb6_vartype)VT_UI1: return v->bVal;
        case (vb6_vartype)VT_BSTR: return v->bstrVal ? _wtoi(v->bstrVal) : 0;
        default: return (int32_t)v->lVal;
    }
}

// 找到并锁定资源; 返回数据指针, *outSize 收字节数。找不到返回 NULL (调用侧抛 326)。
static const void* vb6_ResLoad(const vb6_VARIANT* id, const wchar_t* typeName,
                               int32_t typeId, uint32_t* outSize) {
    *outSize = 0;
    const wchar_t* name = vb6_ResNameOf(id);
    LPCWSTR rName = name ? name : MAKEINTRESOURCEW(vb6_ResIdOf(id));
    LPCWSTR rType = typeName ? typeName : MAKEINTRESOURCEW(typeId);
    HRSRC hr = FindResourceW(NULL, rName, rType);
    if (!hr) return NULL;
    HGLOBAL h = LoadResource(NULL, hr);
    if (!h) return NULL;
    const void* p = LockResource(h);
    if (!p) return NULL;
    *outSize = SizeofResource(NULL, hr);
    return p;
}

// rc.exe 会把 .ico 展开成 RT_GROUP_ICON(用户写的那个 id) + 若干重编号的 RT_ICON;
// LoadResPicture 的 id 指的是**组**。读组里首枚 entry 的 nID, 再取对应裸图。
// (RT_GROUP_CURSOR/RT_CURSOR 同构。)
static const void* vb6_ResResolveGroup(const vb6_VARIANT* id, int isCursor, uint32_t* outSize) {
    *outSize = 0;
    const wchar_t* name = vb6_ResNameOf(id);
    LPCWSTR rName = name ? name : MAKEINTRESOURCEW(vb6_ResIdOf(id));
    LPCWSTR grpType = isCursor ? RT_GROUP_CURSOR : RT_GROUP_ICON;
    LPCWSTR imgType = isCursor ? RT_CURSOR : RT_ICON;
    HRSRC hr = FindResourceW(NULL, rName, grpType);
    if (!hr) return NULL;
    HGLOBAL h = LoadResource(NULL, hr);
    const uint8_t* g = h ? (const uint8_t*)LockResource(h) : NULL;
    if (!g) return NULL;
    int32_t count = g[4] | (g[5] << 8);          /* idCount */
    if (count < 1) return NULL;
    const uint8_t* e = g + 6;                     /* 首枚 GRPICONDIRENTRY, 末 2 字节 nID */
    int32_t nID = e[12] | (e[13] << 8);
    HRSRC hr2 = FindResourceW(NULL, MAKEINTRESOURCEW(nID), imgType);
    if (!hr2) return NULL;
    HGLOBAL h2 = LoadResource(NULL, hr2);
    const void* p = h2 ? LockResource(h2) : NULL;
    if (!p) return NULL;
    *outSize = SizeofResource(NULL, hr2);
    return p;
}

vb6_VARIANT vb6_LoadResString(vb6_VARIANT resourceId) {
    vb6_VARIANT ret; memset(&ret, 0, sizeof(ret));
    // Win32 字符串表: 16 条一档 — 资源块 id = id/16 + 1, 档内下标 = id%16
    // (101 → block 7 slot 5, 2026-10-06 probe 实测)。
    // 条目格式 = **WORD 长度前缀 + 该长度的字符** (不是零结尾!) — 本机 rc.exe 产物
    // 逐字节实测: block 7 = 5×[0000](空条目) + [0C 00]"ResString-OK" + 10×[0000],
    // 长度恰好 56 字节。旧的 wcslen 游走把长度词当首字符, 读出 CHR$(12)&s。
    int32_t id = vb6_ResIdOf(&resourceId);
    if (id >= 0) {
        int32_t block = id / 16 + 1;
        int32_t slot = id % 16;
        HRSRC hr = FindResourceW(NULL, MAKEINTRESOURCEW(block), RT_STRING);
        if (hr) {
            HGLOBAL h = LoadResource(NULL, hr);
            const wchar_t* tab = h ? (const wchar_t*)LockResource(h) : NULL;
            if (tab) {
                for (int32_t i = 0; i < slot; i++) tab += 1 + (int32_t)*tab;
                int32_t len = (int32_t)*tab;
                if (len > 0) {
                    wchar_t* buf = (wchar_t*)malloc(((size_t)len + 1) * sizeof(wchar_t));
                    if (buf) {
                        memcpy(buf, tab + 1, (size_t)len * sizeof(wchar_t));
                        buf[len] = L'\0';
                        BSTR b = vb6_BSTR_FromStr(buf);
                        free(buf);
                        return vb6_VariantString(b);
                    }
                }
                return vb6_VariantString(vb6_BSTR_Empty());
            }
        }
    }
    vb6_ErrRaiseNumber(326);   /* Resource with identifier not found */
    return ret;
}

// 常见图片文件的字节签名 (vb6_ResSigKind 用)
static int vb6_ResSigIsOleStreamable(const void* data, uint32_t size) {
    const uint8_t* d = (const uint8_t*)data;
    if (size < 8 || !d) return 0;
    if (d[0] == 0x42 && d[1] == 0x4D) return 1;                          /* 'BM' */
    if (d[0] == 0xFF && d[1] == 0xD8 && d[2] == 0xFF) return 1;          /* JPEG */
    if (d[0] == 0x89 && d[1] == 0x50 && d[2] == 0x4E && d[3] == 0x47) return 1;  /* PNG */
    if (d[0] == 0x47 && d[1] == 0x49 && d[2] == 0x46 && d[3] == 0x38) return 1;  /* GIF8 */
    if (d[0] == 0x00 && d[1] == 0x00 && d[2] == 0x01 && d[3] == 0x00) return 1;  /* ICO */
    return 0;
}

// OleLoadPicture 流路径 — PNG/JPEG/GIF/BMP/ICO 全套 (OLE 内建 GDI+ 解码)。
static IPicture* vb6_ResPicViaOle(const void* data, uint32_t size) {
    IPicture* pic = NULL;
    HGLOBAL hg = GlobalAlloc(GMEM_MOVEABLE, size);
    if (!hg) return NULL;
    void* pv = GlobalLock(hg);
    if (!pv) { GlobalFree(hg); return NULL; }
    memcpy(pv, data, size);
    GlobalUnlock(hg);
    IStream* st = NULL;
    if (SUCCEEDED(CreateStreamOnHGlobal(hg, TRUE, &st)) && st) {
        OleLoadPicture(st, 0, FALSE, &IID_IPicture, (void**)&pic);
        st->lpVtbl->Release(st);
    } else {
        GlobalFree(hg);
    }
    return pic;
}

// WIC 路径 — OleLoadPicture 不认的格式 (WebP; SVG 在装了 SVG 解码扩展的机器上)。
// CreateDecoderFromStream 是厂商无关入口, 系统装了什么 WIC 解码器就能吃什么。
static IPicture* vb6_ResPicViaWic(const void* data, uint32_t size) {
    static const GUID kWICFactory   = {0xcacaf262,0x9370,0x4615,{0xa1,0x3b,0x9f,0x55,0x39,0xda,0x4c,0x0a}};
    static const GUID kWICFactoryI  = {0xec5ec8a9,0xc395,0x4314,{0x9c,0x77,0x54,0xd7,0xa9,0x35,0xff,0x70}};
    static const GUID kPixFmtBGRA   = {0x6fddc324,0x4e03,0x4bfe,{0xb1,0x85,0x3d,0x77,0x76,0x8d,0xc9,0x10}};
    IPicture* pic = NULL;
    IWICImagingFactory* fac = NULL;
    IStream* st = NULL;
    HGLOBAL hg = NULL;
    IWICBitmapDecoder* dec = NULL;
    IWICBitmapFrameDecode* frame = NULL;
    IWICFormatConverter* conv = NULL;
    HRESULT wicHr = CoCreateInstance(&kWICFactory, NULL, CLSCTX_INPROC_SERVER,
                                &kWICFactoryI, (void**)&fac);
    hg = GlobalAlloc(GMEM_MOVEABLE, size);
    if (hg) {
        void* pv = GlobalLock(hg);
        if (pv) { memcpy(pv, data, size); GlobalUnlock(hg); }
        if (SUCCEEDED(CreateStreamOnHGlobal(hg, TRUE, &st)) && st) {
            HRESULT hrDec = fac->lpVtbl->CreateDecoderFromStream(fac, st, NULL,
                              WICDecodeMetadataCacheOnDemand, &dec);
            HRESULT hrFrame = dec ? dec->lpVtbl->GetFrame(dec, 0, &frame) : -1;
            HRESULT hrConv = (!dec || SUCCEEDED(hrFrame)) ? fac->lpVtbl->CreateFormatConverter(fac, &conv) : -1;
            HRESULT hrInit = conv ? conv->lpVtbl->Initialize(conv, (IWICBitmapSource*)frame,
                              &kPixFmtBGRA, WICBitmapDitherTypeNone, NULL, 0.0,
                              WICBitmapPaletteTypeCustom) : -1;
            if (SUCCEEDED(hrDec) && dec && SUCCEEDED(hrFrame) && frame
                && SUCCEEDED(hrConv) && conv && SUCCEEDED(hrInit)) {
                UINT w = 0, hgt = 0;
                conv->lpVtbl->GetSize(conv, &w, &hgt);
                if (w && hgt) {
                    BITMAPINFO bmi; memset(&bmi, 0, sizeof(bmi));
                    bmi.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
                    bmi.bmiHeader.biWidth = (LONG)w;
                    bmi.bmiHeader.biHeight = -(LONG)hgt;   /* top-down */
                    bmi.bmiHeader.biPlanes = 1;
                    bmi.bmiHeader.biBitCount = 32;
                    bmi.bmiHeader.biCompression = BI_RGB;
                    void* bits = NULL;
                    HBITMAP hb = CreateDIBSection(NULL, &bmi, DIB_RGB_COLORS, &bits, NULL, 0);
                    /* CopyPixels(prc, cbStride, cbBufferSize, buf) — 第三参是**总缓冲**
                       (stride*height), 此前误传单行步长 → INSUFFICIENTBUFFER。 */
                    HRESULT hrCopy = hb ? conv->lpVtbl->CopyPixels(conv, NULL, w * 4, w * 4 * hgt, (BYTE*)bits) : -1;
                    if (hb && bits && SUCCEEDED(hrCopy)) {
                        PICTDESC pd; memset(&pd, 0, sizeof(pd));
                        pd.cbSizeofstruct = sizeof(pd);
                        pd.picType = PICTYPE_BITMAP;
                        pd.bmp.hbitmap = hb;
                        if (FAILED(OleCreatePictureIndirect(&pd, &IID_IPicture, TRUE, (void**)&pic)))
                            pic = NULL;
                        if (!pic) DeleteObject(hb);   /* fOwn=TRUE 失败时句柄归我们收尾 */
                    } else if (hb) {
                        DeleteObject(hb);
                    }
                }
            }
        } else {
            GlobalFree(hg);
        }
    }
    if (conv) conv->lpVtbl->Release(conv);
    if (frame) frame->lpVtbl->Release(frame);
    if (dec) dec->lpVtbl->Release(dec);
    if (st) st->lpVtbl->Release(st);
    if (fac) fac->lpVtbl->Release(fac);
    return pic;
}

vb6_VARIANT vb6_LoadResPicture(vb6_VARIANT resourceId, vb6_VARIANT resourceType) {
    vb6_VARIANT ret; memset(&ret, 0, sizeof(ret));
    // VB6 的 format: 0=vbResBitmap, 1=vbResIcon, 2=vbResCursor; 字符串格式名也收
    // ("BITMAP"/"ICON"/"CURSOR" 及自定义类型名 —— 语料常见把 PNG/JPEG/WebP 整个
    // 文件挂成 "PNG" 之类的自定义资源类型, 这里按**字节签名**分流解码, 不认类型名)。
    const wchar_t* typeName = vb6_ResNameOf(&resourceType);
    int32_t fmt = typeName ? -1 : vb6_ResIdOf(&resourceType);
    LPCWSTR rType;
    if      (typeName)                      rType = typeName;
    else if (fmt == 0 /*vbResBitmap*/)      rType = RT_BITMAP;
    else if (fmt == 1 /*vbResIcon*/)        rType = RT_ICON;
    else if (fmt == 2 /*vbResCursor*/)      rType = RT_CURSOR;
    else                                    rType = RT_BITMAP;  /* 越界值落 bitmap, 比静默空值可排查 */
    int32_t fmtIsIcon = (fmt == 1) || (typeName && wcsicmp(typeName, L"ICON") == 0);
    int32_t fmtIsCur  = (fmt == 2) || (typeName && wcsicmp(typeName, L"CURSOR") == 0);
    int32_t fmtIsBmp  = (fmt == 0) || (typeName && wcsicmp(typeName, L"BITMAP") == 0)
                        || (!typeName && fmt != 0 && fmt != 1 && fmt != 2);

    uint32_t size = 0;
    const void* data = vb6_ResLoad(&resourceId, rType, fmt, &size);
    if ((!data || !size) && (fmtIsIcon || fmtIsCur)) {
        /* rc.exe 展开的图标: id 落在组 (RT_GROUP_ICON/CURSOR), 按组解析出裸图 */
        data = vb6_ResResolveGroup(&resourceId, fmtIsCur, &size);
    }
    if (!data || !size) { vb6_ErrRaiseNumber(326); return ret; }

    vb6_OleEnsureInit();
    IPicture* pic = NULL;
    const uint8_t* d8 = (const uint8_t*)data;
    if (fmtIsCur) {
        // RT_CURSOR 裸图标图 (BITMAPINFOHEADER+XOR/AND), CreateIconFromResourceEx 直接吃。
        HICON hc = CreateIconFromResourceEx((PBYTE)data, size, FALSE, 0x00030000,
                                            0, 0, LR_DEFAULTCOLOR);
        if (hc) {
            PICTDESC pd; memset(&pd, 0, sizeof(pd));
            pd.cbSizeofstruct = sizeof(pd);
            pd.picType = PICTYPE_ICON;   /* OLE PICTDESC 没有 cursor 档、本 SDK 也没有 PICTYPE_CURSOR —— HCURSOR 经 icon 槽传 HANDLE, 取句柄侧不分这两类 */
            pd.icon.hicon = (HICON)hc;
            if (FAILED(OleCreatePictureIndirect(&pd, &IID_IPicture, TRUE, (void**)&pic))) pic = NULL;
        }
    } else if (fmtIsIcon && !(size >= 4 && d8[0] == 0 && d8[1] == 0 && d8[2] == 1)) {
        // RT_ICON 裸图标图 (无 .ico 文件头); 若实际存的是整枚 .ico 文件则落通用流路径。
        HICON hi = CreateIconFromResourceEx((PBYTE)data, size, TRUE, 0x00030000,
                                            0, 0, LR_DEFAULTCOLOR);
        if (hi) {
            PICTDESC pd; memset(&pd, 0, sizeof(pd));
            pd.cbSizeofstruct = sizeof(pd);
            pd.picType = PICTYPE_ICON;
            pd.icon.hicon = hi;
            if (FAILED(OleCreatePictureIndirect(&pd, &IID_IPicture, TRUE, (void**)&pic))) pic = NULL;
        }
    } else if (fmtIsBmp && !(size >= 2 && d8[0] == 0x42 && d8[1] == 0x4D)) {
        // RT_BITMAP 数据 = 打包 DIB (BITMAPINFOHEADER + 调色板 + 位数据, 无文件头)。
        // 补一个 BITMAPFILEHEADER 走 OleLoadPicture 流, 与 vb6_LoadPictureEx 同出口。
        const BITMAPINFOHEADER* bi = (const BITMAPINFOHEADER*)data;
        DWORD colors = bi->biClrUsed ? bi->biClrUsed
                     : (bi->biBitCount <= 8 ? (1u << bi->biBitCount) : 0u);
        uint32_t total = 14 + size;
        BYTE* bmp = (BYTE*)malloc(total);
        if (bmp) {
            BITMAPFILEHEADER* fh = (BITMAPFILEHEADER*)bmp;
            fh->bfType = 0x4D42;                       /* 'BM' */
            fh->bfSize = total;
            fh->bfReserved1 = fh->bfReserved2 = 0;
            fh->bfOffBits = 14 + bi->biSize + colors * 4;
            memcpy(bmp + 14, data, size);
            pic = vb6_ResPicViaWic(bmp, total);
            if (!pic) pic = vb6_ResPicViaOle(bmp, total);
            free(bmp);
        }
    } else {
        // 整张图片文件 (BMP/PNG/JPEG/GIF/ICO/WebP/… 签名): WIC 优先 (新系统上
        // OleLoadPicture 的流路已返 E_FAIL, 且 WIC 覆盖 WebP/已装扩展的 SVG), OLE 兜底。
        pic = vb6_ResPicViaWic(data, size);
        if (!pic) pic = vb6_ResPicViaOle(data, size);
    }
    if (!pic) pic = vb6_ResPicViaWic(data, size);   /* WebP / 装了解码扩展的 SVG 等 */
    if (!pic) { vb6_ErrRaiseNumber(326); return ret; }
    return vb6_VariantObject((void*)pic);
}

vb6_VARIANT vb6_LoadResData(vb6_VARIANT resourceId, vb6_VARIANT resourceType) {
    vb6_VARIANT ret; memset(&ret, 0, sizeof(ret));
    // format: 字符串 (rc 侧的资源类型名, 如 "CUSTOM"/"JSCRIPT"/"BITMAP") 或
    // 数字 (直接当 Win32 资源类型码: 1=CURSOR 2=BITMAP 3=ICON 10=RCDATA…)。
    const wchar_t* typeName = vb6_ResNameOf(&resourceType);
    int32_t typeId = typeName ? 10 /*RT_RCDATA*/ : vb6_ResIdOf(&resourceType);
    uint32_t size = 0;
    const void* data = vb6_ResLoad(&resourceId, typeName, typeId, &size);
    if (!data || !size) { vb6_ErrRaiseNumber(326); return ret; }
    struct vb6_SafeArray1D* arr = vb6_SafeArrayCreate1D(vb6_sa_byte, 0, (int32_t)size - 1);
    if (!arr) return ret;
    memcpy(arr->data, data, size);
    return vb6_VariantArray(arr);
}

// ============================================================
// VB.Global 伪对象 (VB6 运行时库 "VB" / vb6.olb 的 Global 单例)
//   Dim o As VB.Global : Set o = VB.Global
//   o.LoadResData(id, type) / o.LoadResPicture(id, type) / o.LoadResString(id)
//   o.Load Form1 / o.Unload Form1 / o.LoadPicture(path) / o.SavePicture pic, path
//   o.App / o.Clipboard / o.Screen / o.Printer / o.Forms / o.Printers / o.Licenses
// c32bppDIB.cls 等库代码用它取资源；一个最小 IDispatch 单例，把 VBGlobal
// (vb6.olb) 的 16 个成员转发到 RTL 既有出口。GetTypeInfoCount=0，晚绑定走
// GetIDsOfNames+Invoke。指针/句柄一律 void* / intptr_t，不按 VB6 的 32 位 Long 截断。
// ============================================================
typedef struct vb6_VBGlobalObj {
    IDispatchVtbl* lpVtbl;
    LONG refCount;
} vb6_VBGlobalObj;

#define VBG_D_LOADRESDATA       1
#define VBG_D_LOADRESPICTURE    2
#define VBG_D_LOADRESSTRING     3
#define VBG_D_LOAD              4
#define VBG_D_UNLOAD            5
#define VBG_D_APP               6
#define VBG_D_SCREEN            7
#define VBG_D_CLIPBOARD         8
#define VBG_D_PRINTER           9
#define VBG_D_FORMS             10
#define VBG_D_PRINTERS          11
#define VBG_D_LOADRESSTRINGOLD  12
#define VBG_D_LOADPICTUREOLD    13
#define VBG_D_SAVEPICTURE       14
#define VBG_D_LOADPICTURE       15
#define VBG_D_LICENSES          16

/* COM 实参 → BSTR：VT_BSTR 借用；其它档按 VB 转换（新枚 BSTR，*owned=1 由调用方释放）。 */
static BSTR vbglobalArgBstr(const VARIANT* v, int* owned) {
    if (owned) *owned = 0;
    if (!v) return NULL;
    if (v->vt == VT_BSTR) return v->bstrVal;
    vb6_VARIANT tmp;
    memcpy(&tmp, v, sizeof(tmp));
    BSTR s = vb6_VariantToString(tmp);
    if (owned) *owned = 1;
    return s;
}

static HRESULT STDMETHODCALLTYPE vbglobal_QueryInterface(IDispatch* self, REFIID riid, void** ppv) {
    if (!ppv) return E_POINTER;
    *ppv = NULL;
    if (IsEqualIID(riid, &IID_IUnknown) || IsEqualIID(riid, &IID_IDispatch)) {
        *ppv = self;
        self->lpVtbl->AddRef(self);
        return S_OK;
    }
    return E_NOINTERFACE;
}
static ULONG STDMETHODCALLTYPE vbglobal_AddRef(IDispatch* self) {
    return (ULONG)InterlockedIncrement(&((vb6_VBGlobalObj*)self)->refCount);
}
static ULONG STDMETHODCALLTYPE vbglobal_Release(IDispatch* self) {
    return (ULONG)InterlockedDecrement(&((vb6_VBGlobalObj*)self)->refCount);
}
static HRESULT STDMETHODCALLTYPE vbglobal_GetTypeInfoCount(IDispatch* self, UINT* pctinfo) {
    (void)self;
    if (pctinfo) *pctinfo = 0;
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE vbglobal_GetTypeInfo(IDispatch* self, UINT iTInfo,
                                                       LCID lcid, ITypeInfo** ppTInfo) {
    (void)self; (void)iTInfo; (void)lcid;
    if (ppTInfo) *ppTInfo = NULL;
    return E_NOTIMPL;
}
static HRESULT STDMETHODCALLTYPE vbglobal_GetIDsOfNames(IDispatch* self, REFIID riid,
                                                         LPOLESTR* rgszNames, UINT cNames,
                                                         LCID lcid, DISPID* rgDispId) {
    (void)self; (void)riid; (void)lcid;
    if (!rgszNames || !rgDispId) return E_POINTER;
    for (UINT i = 0; i < cNames; i++) {
        const wchar_t* n = rgszNames[i];
        if (!n) { rgDispId[i] = DISPID_UNKNOWN; return DISP_E_UNKNOWNNAME; }
        if      (_wcsicmp(n, L"LoadResData")     == 0) rgDispId[i] = VBG_D_LOADRESDATA;
        else if (_wcsicmp(n, L"LoadResPicture")  == 0) rgDispId[i] = VBG_D_LOADRESPICTURE;
        else if (_wcsicmp(n, L"LoadResString")   == 0) rgDispId[i] = VBG_D_LOADRESSTRING;
        else if (_wcsicmp(n, L"Load")            == 0) rgDispId[i] = VBG_D_LOAD;
        else if (_wcsicmp(n, L"Unload")          == 0) rgDispId[i] = VBG_D_UNLOAD;
        else if (_wcsicmp(n, L"App")             == 0) rgDispId[i] = VBG_D_APP;
        else if (_wcsicmp(n, L"Screen")          == 0) rgDispId[i] = VBG_D_SCREEN;
        else if (_wcsicmp(n, L"Clipboard")       == 0) rgDispId[i] = VBG_D_CLIPBOARD;
        else if (_wcsicmp(n, L"Printer")         == 0) rgDispId[i] = VBG_D_PRINTER;
        else if (_wcsicmp(n, L"Forms")           == 0) rgDispId[i] = VBG_D_FORMS;
        else if (_wcsicmp(n, L"Printers")        == 0) rgDispId[i] = VBG_D_PRINTERS;
        else if (_wcsicmp(n, L"LoadResStringOld")== 0) rgDispId[i] = VBG_D_LOADRESSTRINGOLD;
        else if (_wcsicmp(n, L"LoadPictureOld")  == 0) rgDispId[i] = VBG_D_LOADPICTUREOLD;
        else if (_wcsicmp(n, L"SavePicture")     == 0) rgDispId[i] = VBG_D_SAVEPICTURE;
        else if (_wcsicmp(n, L"LoadPicture")     == 0) rgDispId[i] = VBG_D_LOADPICTURE;
        else if (_wcsicmp(n, L"Licenses")        == 0) rgDispId[i] = VBG_D_LICENSES;
        else { rgDispId[i] = DISPID_UNKNOWN; return DISP_E_UNKNOWNNAME; }
    }
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE vbglobal_Invoke(IDispatch* self, DISPID dispIdMember,
                                                 REFIID riid, LCID lcid, WORD wFlags,
                                                 DISPPARAMS* pdp, VARIANT* pVarResult,
                                                 EXCEPINFO* pexcep, UINT* puArgErr) {
    (void)self; (void)riid; (void)lcid; (void)wFlags; (void)pexcep; (void)puArgErr;
    extern void vb6_UnloadForm(void* hwnd);
    if (!pdp) return E_INVALIDARG;
    if (pVarResult) VariantInit(pVarResult);
    /* COM 约定: rgvarg 逆序，首个形参在 rgvarg[cArgs-1] */
    switch (dispIdMember) {
    case VBG_D_LOADRESSTRING:
    case VBG_D_LOADRESSTRINGOLD: {
        if (pdp->cArgs < 1 || !pdp->rgvarg) return DISP_E_BADPARAMCOUNT;
        vb6_VARIANT a0; memcpy(&a0, &pdp->rgvarg[pdp->cArgs - 1], sizeof(a0));
        vb6_VARIANT out = vb6_LoadResString(a0);
        if (pVarResult) memcpy(pVarResult, &out, sizeof(out));
        else vb6_VariantClear(&out);
        return S_OK;
    }
    case VBG_D_LOADRESDATA:
    case VBG_D_LOADRESPICTURE: {
        if (pdp->cArgs < 2 || !pdp->rgvarg) return DISP_E_BADPARAMCOUNT;
        vb6_VARIANT a0, a1;
        memcpy(&a0, &pdp->rgvarg[pdp->cArgs - 1], sizeof(a0));
        memcpy(&a1, &pdp->rgvarg[pdp->cArgs - 2], sizeof(a1));
        vb6_VARIANT out = (dispIdMember == VBG_D_LOADRESDATA)
            ? vb6_LoadResData(a0, a1)
            : vb6_LoadResPicture(a0, a1);
        if (pVarResult) memcpy(pVarResult, &out, sizeof(out));
        else vb6_VariantClear(&out);
        return S_OK;
    }
    case VBG_D_LOAD:
    case VBG_D_UNLOAD: {
        if (pdp->cArgs < 1 || !pdp->rgvarg) return DISP_E_BADPARAMCOUNT;
        vb6_VARIANT a0; memcpy(&a0, &pdp->rgvarg[pdp->cArgs - 1], sizeof(a0));
        void* obj = vb6_VariantToObjectVal(a0);
        /* 实参经 vb6_ComPackObject 打包：宿主对象 (窗体 HWND) 被包成 Vb6HostWrap,
           这里解开到真实 HWND 再交给 vb6_LoadForm / vb6_UnloadForm。 */
        { extern void* vb6_UC_UnwrapHost(void* obj); obj = vb6_UC_UnwrapHost(obj); }
        if (dispIdMember == VBG_D_LOAD) vb6_LoadForm(obj);
        else                            vb6_UnloadForm(obj);
        return S_OK;
    }
    case VBG_D_LOADPICTURE:
    case VBG_D_LOADPICTUREOLD: {
        if (pdp->cArgs < 1 || !pdp->rgvarg) return DISP_E_BADPARAMCOUNT;
        int owned = 0;
        BSTR path = vbglobalArgBstr(&pdp->rgvarg[pdp->cArgs - 1], &owned);
        void* pic = vb6_LoadPictureEx(path);
        if (owned && path) SysFreeString(path);
        vb6_VARIANT out = vb6_VariantObject(pic);
        if (pVarResult) memcpy(pVarResult, &out, sizeof(out));
        else vb6_VariantClear(&out);
        return S_OK;
    }
    case VBG_D_SAVEPICTURE: {
        if (pdp->cArgs < 2 || !pdp->rgvarg) return DISP_E_BADPARAMCOUNT;
        vb6_VARIANT aPic; memcpy(&aPic, &pdp->rgvarg[pdp->cArgs - 1], sizeof(aPic));
        void* pic = vb6_VariantToObjectVal(aPic);
        { extern void* vb6_UC_UnwrapHost(void* obj); pic = vb6_UC_UnwrapHost(pic); }
        int owned = 0;
        BSTR fn = vbglobalArgBstr(&pdp->rgvarg[pdp->cArgs - 2], &owned);
        vb6_SavePicture(pic, fn);
        if (owned && fn) SysFreeString(fn);
        return S_OK;
    }
    case VBG_D_APP:
    case VBG_D_CLIPBOARD:
    case VBG_D_LICENSES: {
        void* obj = (dispIdMember == VBG_D_APP) ? vb6_App_Object()
                  : (dispIdMember == VBG_D_CLIPBOARD) ? vb6_Clipboard_Object()
                  : vb6_Licenses_Object();
        if (pVarResult && obj) {
            vb6_VARIANT out = vb6_VariantObject(obj);
            memcpy(pVarResult, &out, sizeof(out));
        }
        return S_OK;
    }
    case VBG_D_SCREEN:
    case VBG_D_PRINTER:
    case VBG_D_FORMS:
    case VBG_D_PRINTERS: {
        /* b992: 四个成员各有一枚晚绑定 IDispatch 单例 (vb6rtl_system.c)。b990 曾因
           Screen/Printer 是哨兵、Forms/Printers 是原生 Collection 而返回 Empty; 现在
           晚绑定 `g.Screen.Width` / `g.Printer.hDC` / `g.Forms.Count` / `g.Printers.Count`
           与静态折叠同源同口径。 */
        void* obj = (dispIdMember == VBG_D_SCREEN) ? vb6_Screen_Dispatch()
                  : (dispIdMember == VBG_D_PRINTER) ? vb6_Printer_Dispatch()
                  : (dispIdMember == VBG_D_FORMS) ? vb6_Forms_Dispatch()
                  : vb6_Printers_Dispatch();
        if (pVarResult && obj) {
            vb6_VARIANT out = vb6_VariantObject(obj);
            memcpy(pVarResult, &out, sizeof(out));
        }
        return S_OK;
    }
    default:
        return DISP_E_MEMBERNOTFOUND;
    }
}
static IDispatchVtbl g_vbGlobalVtbl = {
    vbglobal_QueryInterface,
    vbglobal_AddRef,
    vbglobal_Release,
    vbglobal_GetTypeInfoCount,
    vbglobal_GetTypeInfo,
    vbglobal_GetIDsOfNames,
    vbglobal_Invoke,
};
static vb6_VBGlobalObj g_vbGlobalObj = { &g_vbGlobalVtbl, 1 };
void* vb6_VB_Global = &g_vbGlobalObj;

// ============================================================
// b990: VB.Licenses collection + LicenseInfo (vb6.olb VBGlobal.Licenses /
//   VBRUN Licenses / LicenseInfo)
//     VB.Licenses.Add "MSComctlLib.ListView", "key"
//     Debug.Print VB.Licenses.Count / VB.Licenses(1).ProgId / .LicenseKey
//     VB.Licenses.Remove 1 / VB.Licenses.Clear
//   1-based 集合; 条目存 SysAllocString 副本. Item 每次交回一枚独立的 LicenseInfo
//   IDispatch (ProgId / LicenseKey 两个只读属性). 对象指针一律 IDispatch*/void*.
// ============================================================
#define VB6_LICENSES_MAX 64

typedef struct vb6_LicenseInfoObj {
    IDispatchVtbl* lpVtbl;
    LONG refCount;
    BSTR progId;
    BSTR licenseKey;
} vb6_LicenseInfoObj;

typedef struct vb6_LicensesObj {
    IDispatchVtbl* lpVtbl;
    LONG refCount;
} vb6_LicensesObj;

static BSTR g_licenseProgId[VB6_LICENSES_MAX];
static BSTR g_licenseKey[VB6_LICENSES_MAX];
static int  g_licenseCount = 0;

#define VBLI_D_PROGID      1
#define VBLI_D_LICENSEKEY  2

static HRESULT STDMETHODCALLTYPE vbli_QueryInterface(IDispatch* self, REFIID riid, void** ppv) {
    if (!ppv) return E_POINTER;
    *ppv = NULL;
    if (IsEqualIID(riid, &IID_IUnknown) || IsEqualIID(riid, &IID_IDispatch)) {
        *ppv = self;
        self->lpVtbl->AddRef(self);
        return S_OK;
    }
    return E_NOINTERFACE;
}
static ULONG STDMETHODCALLTYPE vbli_AddRef(IDispatch* self) {
    return (ULONG)InterlockedIncrement(&((vb6_LicenseInfoObj*)self)->refCount);
}
static ULONG STDMETHODCALLTYPE vbli_Release(IDispatch* self) {
    vb6_LicenseInfoObj* o = (vb6_LicenseInfoObj*)self;
    LONG n = InterlockedDecrement(&o->refCount);
    if (n > 0) return (ULONG)n;
    if (o->progId) SysFreeString(o->progId);
    if (o->licenseKey) SysFreeString(o->licenseKey);
    free(o);
    return 0;
}
static HRESULT STDMETHODCALLTYPE vbli_GetTypeInfoCount(IDispatch* self, UINT* pctinfo) {
    (void)self;
    if (pctinfo) *pctinfo = 0;
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE vbli_GetTypeInfo(IDispatch* self, UINT iTInfo,
                                                   LCID lcid, ITypeInfo** ppTInfo) {
    (void)self; (void)iTInfo; (void)lcid;
    if (ppTInfo) *ppTInfo = NULL;
    return E_NOTIMPL;
}
static HRESULT STDMETHODCALLTYPE vbli_GetIDsOfNames(IDispatch* self, REFIID riid,
                                                    LPOLESTR* rgszNames, UINT cNames,
                                                    LCID lcid, DISPID* rgDispId) {
    (void)self; (void)riid; (void)lcid;
    if (!rgszNames || !rgDispId) return E_POINTER;
    for (UINT i = 0; i < cNames; i++) {
        const wchar_t* n = rgszNames[i];
        if (!n) { rgDispId[i] = DISPID_UNKNOWN; return DISP_E_UNKNOWNNAME; }
        if      (_wcsicmp(n, L"ProgId")     == 0) rgDispId[i] = VBLI_D_PROGID;
        else if (_wcsicmp(n, L"LicenseKey") == 0) rgDispId[i] = VBLI_D_LICENSEKEY;
        else { rgDispId[i] = DISPID_UNKNOWN; return DISP_E_UNKNOWNNAME; }
    }
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE vbli_Invoke(IDispatch* self, DISPID dispIdMember,
                                              REFIID riid, LCID lcid, WORD wFlags,
                                              DISPPARAMS* pdp, VARIANT* pVarResult,
                                              EXCEPINFO* pexcep, UINT* puArgErr) {
    (void)riid; (void)lcid; (void)wFlags; (void)pdp; (void)pexcep; (void)puArgErr;
    vb6_LicenseInfoObj* o = (vb6_LicenseInfoObj*)self;
    if (!pVarResult) return S_OK;
    VariantInit(pVarResult);
    if (dispIdMember == VBLI_D_PROGID) {
        pVarResult->vt = VT_BSTR;
        pVarResult->bstrVal = SysAllocString(o->progId ? o->progId : L"");
        return S_OK;
    }
    if (dispIdMember == VBLI_D_LICENSEKEY) {
        pVarResult->vt = VT_BSTR;
        pVarResult->bstrVal = SysAllocString(o->licenseKey ? o->licenseKey : L"");
        return S_OK;
    }
    return DISP_E_MEMBERNOTFOUND;
}
static IDispatchVtbl g_licenseInfoVtbl = {
    vbli_QueryInterface,
    vbli_AddRef,
    vbli_Release,
    vbli_GetTypeInfoCount,
    vbli_GetTypeInfo,
    vbli_GetIDsOfNames,
    vbli_Invoke,
};

static vb6_LicenseInfoObj* vb6_LicenseInfoNew(BSTR progId, BSTR key) {
    vb6_LicenseInfoObj* o = (vb6_LicenseInfoObj*)calloc(1, sizeof(vb6_LicenseInfoObj));
    if (!o) return NULL;
    o->lpVtbl = &g_licenseInfoVtbl;
    o->refCount = 1;
    o->progId = SysAllocString(progId ? progId : L"");
    o->licenseKey = SysAllocString(key ? key : L"");
    return o;
}

/* b994: Licenses._NewEnum —— IEnumVARIANT 逐项交 LicenseInfo (建枚举时深拷贝条目;
   枚举期间的 Add/Remove/Clear 不影响本轮). For Each lic In Licenses / g.Licenses:
   vb6_ForEach_Init 调 DISPID -4 -> VT_UNKNOWN -> QI IID_IEnumVARIANT -> Next(1). */
typedef struct vb6_LicensesEnum {
    const IEnumVARIANTVtbl* lpVtbl;
    LONG refCount;
    int32_t total;
    int32_t pos;
    BSTR* progIds;
    BSTR* keys;
} vb6_LicensesEnum;

static const IEnumVARIANTVtbl g_vb6LicensesEnumVtbl;

static void vb6_LicensesEnumFreeData(vb6_LicensesEnum* e) {
    if (e->progIds) {
        for (int32_t i = 0; i < e->total; i++)
            if (e->progIds[i]) SysFreeString(e->progIds[i]);
        free(e->progIds);
        e->progIds = NULL;
    }
    if (e->keys) {
        for (int32_t i = 0; i < e->total; i++)
            if (e->keys[i]) SysFreeString(e->keys[i]);
        free(e->keys);
        e->keys = NULL;
    }
    e->total = 0;
    e->pos = 0;
}

static vb6_LicensesEnum* vb6_LicensesEnumNew(void) {
    vb6_LicensesEnum* e = (vb6_LicensesEnum*)calloc(1, sizeof(vb6_LicensesEnum));
    if (!e) return NULL;
    e->lpVtbl = &g_vb6LicensesEnumVtbl;
    e->refCount = 1;
    e->total = g_licenseCount;
    e->pos = 0;
    if (e->total > 0) {
        e->progIds = (BSTR*)calloc((size_t)e->total, sizeof(BSTR));
        e->keys = (BSTR*)calloc((size_t)e->total, sizeof(BSTR));
        if (!e->progIds || !e->keys) { vb6_LicensesEnumFreeData(e); free(e); return NULL; }
        for (int32_t i = 0; i < e->total; i++) {
            e->progIds[i] = SysAllocString(g_licenseProgId[i] ? g_licenseProgId[i] : L"");
            e->keys[i] = SysAllocString(g_licenseKey[i] ? g_licenseKey[i] : L"");
        }
    }
    return e;
}

static HRESULT STDMETHODCALLTYPE vble_QueryInterface(IEnumVARIANT* self, REFIID riid, void** ppv) {
    if (!ppv) return E_POINTER;
    *ppv = NULL;
    if (IsEqualIID(riid, &IID_IUnknown) || IsEqualIID(riid, &IID_IEnumVARIANT)
        || IsEqualIID(riid, &IID_IDispatch)) {
        *ppv = (void*)self;
        self->lpVtbl->AddRef(self);
        return S_OK;
    }
    return E_NOINTERFACE;
}
static ULONG STDMETHODCALLTYPE vble_AddRef(IEnumVARIANT* self) {
    return (ULONG)InterlockedIncrement(&((vb6_LicensesEnum*)self)->refCount);
}
static ULONG STDMETHODCALLTYPE vble_Release(IEnumVARIANT* self) {
    vb6_LicensesEnum* e = (vb6_LicensesEnum*)self;
    LONG left = InterlockedDecrement(&e->refCount);
    if (left == 0) {
        vb6_LicensesEnumFreeData(e);
        free(e);
    }
    return (ULONG)left;
}
static HRESULT STDMETHODCALLTYPE vble_Next(IEnumVARIANT* self, ULONG celt,
                                           VARIANT* rgVar, ULONG* pCeltFetched) {
    vb6_LicensesEnum* e = (vb6_LicensesEnum*)self;
    if (pCeltFetched) *pCeltFetched = 0;
    if (!rgVar) return E_POINTER;
    ULONG got = 0;
    while (got < celt && e->pos < e->total) {
        int32_t idx = e->pos++;
        VariantInit(&rgVar[got]);
        vb6_LicenseInfoObj* li = vb6_LicenseInfoNew(e->progIds[idx], e->keys[idx]);
        if (!li) continue;
        rgVar[got].vt = VT_DISPATCH;
        rgVar[got].pdispVal = (IDispatch*)li;
        got++;
    }
    if (pCeltFetched) *pCeltFetched = got;
    return (got == celt) ? S_OK : S_FALSE;
}
static HRESULT STDMETHODCALLTYPE vble_Skip(IEnumVARIANT* self, ULONG celt) {
    vb6_LicensesEnum* e = (vb6_LicensesEnum*)self;
    while (celt > 0 && e->pos < e->total) { e->pos++; celt--; }
    return (e->pos < e->total) ? S_OK : S_FALSE;
}
static HRESULT STDMETHODCALLTYPE vble_Reset(IEnumVARIANT* self) {
    ((vb6_LicensesEnum*)self)->pos = 0;
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE vble_Clone(IEnumVARIANT* self, IEnumVARIANT** ppEnum) {
    vb6_LicensesEnum* e = (vb6_LicensesEnum*)self;
    if (!ppEnum) return E_POINTER;
    *ppEnum = NULL;
    vb6_LicensesEnum* c = (vb6_LicensesEnum*)calloc(1, sizeof(vb6_LicensesEnum));
    if (!c) return E_OUTOFMEMORY;
    c->lpVtbl = &g_vb6LicensesEnumVtbl;
    c->refCount = 1;
    c->total = e->total;
    c->pos = e->pos;
    if (c->total > 0) {
        c->progIds = (BSTR*)calloc((size_t)c->total, sizeof(BSTR));
        c->keys = (BSTR*)calloc((size_t)c->total, sizeof(BSTR));
        if (!c->progIds || !c->keys) { vb6_LicensesEnumFreeData(c); free(c); return E_OUTOFMEMORY; }
        for (int32_t i = 0; i < c->total; i++) {
            c->progIds[i] = SysAllocString(e->progIds[i] ? e->progIds[i] : L"");
            c->keys[i] = SysAllocString(e->keys[i] ? e->keys[i] : L"");
        }
    }
    *ppEnum = (IEnumVARIANT*)c;
    return S_OK;
}
static const IEnumVARIANTVtbl g_vb6LicensesEnumVtbl = {
    vble_QueryInterface,
    vble_AddRef,
    vble_Release,
    vble_Next,
    vble_Skip,
    vble_Reset,
    vble_Clone,
};

#define VBL_D_ITEM      0
#define VBL_D_COUNT     1
#define VBL_D_ADD       2
#define VBL_D_CLEAR     3
#define VBL_D_REMOVE    4
#define VBL_D_NEWENUM  -4

static HRESULT STDMETHODCALLTYPE vbl_QueryInterface(IDispatch* self, REFIID riid, void** ppv) {
    if (!ppv) return E_POINTER;
    *ppv = NULL;
    if (IsEqualIID(riid, &IID_IUnknown) || IsEqualIID(riid, &IID_IDispatch)) {
        *ppv = self;
        self->lpVtbl->AddRef(self);
        return S_OK;
    }
    return E_NOINTERFACE;
}
static ULONG STDMETHODCALLTYPE vbl_AddRef(IDispatch* self) {
    return (ULONG)InterlockedIncrement(&((vb6_LicensesObj*)self)->refCount);
}
static ULONG STDMETHODCALLTYPE vbl_Release(IDispatch* self) {
    LONG n = InterlockedDecrement(&((vb6_LicensesObj*)self)->refCount);
    if (n < 1) { ((vb6_LicensesObj*)self)->refCount = 1; n = 1; }  /* 静态单例 */
    return (ULONG)(n - 1);
}
static HRESULT STDMETHODCALLTYPE vbl_GetTypeInfoCount(IDispatch* self, UINT* pctinfo) {
    (void)self;
    if (pctinfo) *pctinfo = 0;
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE vbl_GetTypeInfo(IDispatch* self, UINT iTInfo,
                                                 LCID lcid, ITypeInfo** ppTInfo) {
    (void)self; (void)iTInfo; (void)lcid;
    if (ppTInfo) *ppTInfo = NULL;
    return E_NOTIMPL;
}
static HRESULT STDMETHODCALLTYPE vbl_GetIDsOfNames(IDispatch* self, REFIID riid,
                                                   LPOLESTR* rgszNames, UINT cNames,
                                                   LCID lcid, DISPID* rgDispId) {
    (void)self; (void)riid; (void)lcid;
    if (!rgszNames || !rgDispId) return E_POINTER;
    for (UINT i = 0; i < cNames; i++) {
        const wchar_t* n = rgszNames[i];
        if (!n) { rgDispId[i] = DISPID_UNKNOWN; return DISP_E_UNKNOWNNAME; }
        if      (_wcsicmp(n, L"Item")     == 0) rgDispId[i] = VBL_D_ITEM;
        else if (_wcsicmp(n, L"Count")    == 0) rgDispId[i] = VBL_D_COUNT;
        else if (_wcsicmp(n, L"Add")      == 0) rgDispId[i] = VBL_D_ADD;
        else if (_wcsicmp(n, L"Clear")    == 0) rgDispId[i] = VBL_D_CLEAR;
        else if (_wcsicmp(n, L"Remove")   == 0) rgDispId[i] = VBL_D_REMOVE;
        else if (_wcsicmp(n, L"_NewEnum") == 0) rgDispId[i] = VBL_D_NEWENUM;
        else { rgDispId[i] = DISPID_UNKNOWN; return DISP_E_UNKNOWNNAME; }
    }
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE vbl_Invoke(IDispatch* self, DISPID dispIdMember,
                                            REFIID riid, LCID lcid, WORD wFlags,
                                            DISPPARAMS* pdp, VARIANT* pVarResult,
                                            EXCEPINFO* pexcep, UINT* puArgErr) {
    (void)self; (void)riid; (void)lcid; (void)wFlags; (void)pexcep; (void)puArgErr;
    if (!pdp) return E_INVALIDARG;
    if (pVarResult) VariantInit(pVarResult);
    switch (dispIdMember) {
    case VBL_D_COUNT:
        if (pVarResult) { pVarResult->vt = VT_I4; pVarResult->lVal = (LONG)g_licenseCount; }
        return S_OK;
    case VBL_D_ITEM: {
        if (pdp->cArgs < 1 || !pdp->rgvarg) return DISP_E_BADPARAMCOUNT;
        vb6_VARIANT ai;
        memcpy(&ai, &pdp->rgvarg[pdp->cArgs - 1], sizeof(ai));
        int idx = -1;
        if (ai.vt == vb6_vtBSTR && ai.bstrVal) {
            for (int i = 0; i < g_licenseCount; i++) {
                if (g_licenseProgId[i] && _wcsicmp(g_licenseProgId[i], ai.bstrVal) == 0) {
                    idx = i; break;
                }
            }
        } else {
            int32_t oneBased = vb6_VariantToLong(ai);
            if (oneBased >= 1 && oneBased <= g_licenseCount) idx = oneBased - 1;
        }
        if (idx < 0) return S_OK;   /* 越界 → Empty */
        if (pVarResult) {
            vb6_LicenseInfoObj* li = vb6_LicenseInfoNew(g_licenseProgId[idx], g_licenseKey[idx]);
            if (li) { pVarResult->vt = VT_DISPATCH; pVarResult->pdispVal = (IDispatch*)li; }
        }
        return S_OK;
    }
    case VBL_D_ADD: {
        if (pdp->cArgs < 1 || !pdp->rgvarg) return DISP_E_BADPARAMCOUNT;
        int ownP = 0, ownK = 0;
        BSTR prog = vbglobalArgBstr(&pdp->rgvarg[pdp->cArgs - 1], &ownP);
        BSTR key = (pdp->cArgs >= 2)
            ? vbglobalArgBstr(&pdp->rgvarg[pdp->cArgs - 2], &ownK) : NULL;
        if (prog && *prog && g_licenseCount < VB6_LICENSES_MAX) {
            int slot = -1;
            for (int i = 0; i < g_licenseCount; i++) {
                if (g_licenseProgId[i] && _wcsicmp(g_licenseProgId[i], prog) == 0) {
                    slot = i; break;
                }
            }
            if (slot < 0) slot = g_licenseCount++;
            if (g_licenseProgId[slot]) SysFreeString(g_licenseProgId[slot]);
            if (g_licenseKey[slot]) SysFreeString(g_licenseKey[slot]);
            g_licenseProgId[slot] = SysAllocString(prog);
            g_licenseKey[slot] = SysAllocString(key ? key : L"");
        }
        if (ownP && prog) SysFreeString(prog);
        if (ownK && key) SysFreeString(key);
        if (pVarResult) {
            /* typelib 原型 Return BSTR; VB6 调用点通常当语句丢弃返回值 */
            pVarResult->vt = VT_BSTR;
            pVarResult->bstrVal = SysAllocString(L"");
        }
        return S_OK;
    }
    case VBL_D_REMOVE: {
        if (pdp->cArgs < 1 || !pdp->rgvarg) return DISP_E_BADPARAMCOUNT;
        vb6_VARIANT ai;
        memcpy(&ai, &pdp->rgvarg[pdp->cArgs - 1], sizeof(ai));
        int idx = -1;
        if (ai.vt == vb6_vtBSTR && ai.bstrVal) {
            for (int i = 0; i < g_licenseCount; i++) {
                if (g_licenseProgId[i] && _wcsicmp(g_licenseProgId[i], ai.bstrVal) == 0) {
                    idx = i; break;
                }
            }
        } else {
            int32_t oneBased = vb6_VariantToLong(ai);
            if (oneBased >= 1 && oneBased <= g_licenseCount) idx = oneBased - 1;
        }
        if (idx >= 0) {
            if (g_licenseProgId[idx]) SysFreeString(g_licenseProgId[idx]);
            if (g_licenseKey[idx]) SysFreeString(g_licenseKey[idx]);
            for (int i = idx; i + 1 < g_licenseCount; i++) {
                g_licenseProgId[i] = g_licenseProgId[i + 1];
                g_licenseKey[i] = g_licenseKey[i + 1];
            }
            g_licenseProgId[g_licenseCount - 1] = NULL;
            g_licenseKey[g_licenseCount - 1] = NULL;
            g_licenseCount--;
        }
        return S_OK;
    }
    case VBL_D_CLEAR: {
        for (int i = 0; i < g_licenseCount; i++) {
            if (g_licenseProgId[i]) SysFreeString(g_licenseProgId[i]);
            if (g_licenseKey[i]) SysFreeString(g_licenseKey[i]);
            g_licenseProgId[i] = NULL;
            g_licenseKey[i] = NULL;
        }
        g_licenseCount = 0;
        return S_OK;
    }
    case VBL_D_NEWENUM: {
        if (!pVarResult) return S_OK;
        vb6_LicensesEnum* e = vb6_LicensesEnumNew();
        if (!e) return E_OUTOFMEMORY;
        pVarResult->vt = VT_UNKNOWN;
        pVarResult->punkVal = (IUnknown*)e;
        return S_OK;
    }
    default:
        return DISP_E_MEMBERNOTFOUND;
    }
}
static IDispatchVtbl g_licensesVtbl = {
    vbl_QueryInterface,
    vbl_AddRef,
    vbl_Release,
    vbl_GetTypeInfoCount,
    vbl_GetTypeInfo,
    vbl_GetIDsOfNames,
    vbl_Invoke,
};
static vb6_LicensesObj g_licensesObj = { &g_licensesVtbl, 1 };
void* vb6_Licenses_Object(void) {
    return (void*)&g_licensesObj;
}

// ============================================================
// Fix 093a: P21-14 / P21-15 — SavePicture / Load 语句
// (vb6rtl.h 早已声明, 但 RTL 里一直没有实现 → LNK2019)
// ============================================================

// SavePicture Picture, "file" — 把 StdPicture (运行时为 IPicture*/IDispatch) 按
// 扩展名编码保存 (jpg/bmp/gif). 用 OLE 的 OleSavePictureFile: 它内部只通过 vtable
// 槽 0 (QueryInterface) 取 IPersistStream, IPicture/IDispatch 的该槽布局相同,
// 故直接强转 LPDISPATCH 安全 (该 API 不做接口专属的虚调用).
void vb6_SavePicture(void* hBitmap, BSTR filename) {
    if (!hBitmap || !filename) return;
#ifdef _WIN32
    OleSavePictureFile((LPDISPATCH)hBitmap, filename);
#else
    (void)hBitmap; (void)filename;
#endif
}

// Load Form — 预加载窗体 (建窗+触发 Form_Load, 不显示)。实现见 vb6forms.c 的
// vb6_LoadForm (抽干延迟 Form_Load 消息); 本 TU 旧版是空桩, 与 vb6forms.c 真实版
// 重定义 (LNK2005), 故删除桩, 单一权威定义落在 vb6forms.c。

// ============================================================
// Fix 105: UserControl/PropertyPage host built-in objects
// Generated C emits UserControl.* / Ambient.* / Extender.* / PropertyPage.* as
// bare global identifiers (e.g. vb6_UserControl_ScaleWidth); previously
// undefined -> C2065. Provide per-process single-instance host state here;
// multi-instance hosting is a later feature block.
// ============================================================
#include <windows.h>
#include "vb6rtl_userctl.h"
#include "vb6forms.h"

// --- Font object instance (ambient font; source for control Font when unset) ---
// czUI fix: 环境字体必须有有效 Name — Bag 重放路径 ReadProperty("Font",
// Ambient.Font) 会把此对象设为控件字体; Name=NULL 时 GdipCreateFontFamily
// 失败 → 所有 GDI+ 文字静默消失 (Charts2020 图表标题/百分比实测)
vb6_ComIface_Font vb6_UserControl_FontObj = { NULL, 8.25f, 0, 0, 0, 0, 400, 0 };
// b975 (AnimatedChart): `UserControl.FontName` / `UserControl.FontSize` 是 VB6 StdFont 的
// Name / Size 快捷属性; 生成代码按**全局变量**读它们 (cgen host-pseudo 表 fontname/fontsize 行)。
// 写侧走 vb6_UC_SetFontName / vb6_UC_SetFontSize (uc_host_window.c), 那两个 setter 把值
// 写回 FontObj (真正生效: Print/TextWidth/TextHeight/DC 字体都读 Font 对象) 并同步这两格读槽。
float vb6_UserControl_FontSize = 8.25f;
BSTR  vb6_UserControl_FontName = NULL;

// --- UserControl host state ---
int32_t vb6_UserControl_ScaleWidth  = 0;
int32_t vb6_UserControl_ScaleHeight = 0;
int32_t vb6_UserControl_ScaleMode   = 1;     // Twip (VB6 default)
// ucSlider (Proyecto1.vbp): `UserControl.DrawWidth = nScale` —— VB6 的 DrawWidth 缺省 1,
// 与 ScaleWidth 同族 (进程级宿主状态, 由 uc_push/pop 按实例存取).
int32_t vb6_UserControl_DrawWidth   = 1;
// 账 #305 第445刀: VB6 UserControl.CurrentX/CurrentY (绘制游标, Single). 与 ScaleWidth/DrawWidth
// 同族的可读写宿主状态槽; 声明见 vb6rtl_userctl.h。缺省 0。
float   vb6_UserControl_CurrentX    = 0.0f;
float   vb6_UserControl_CurrentY    = 0.0f;
void*   vb6_UserControl_hDC          = NULL;
void*   vb6_UserControl_ContainerHwnd = NULL;  // 账 #180: 句柄成员按指针宽度存
int16_t vb6_UserControl_Enabled     = -1;
int32_t vb6_UserControl_MousePointer = 0;
void*   vb6_UserControl_MouseIcon   = NULL;
int32_t vb6_UserControl_OLEDropMode = 0;
// Fix 154-B: UserControl 其余宿主属性定义 (设计期/宿主状态, 初值随意).
void*   vb6_UserControl_Picture = NULL;
void*   vb6_UserControl_MaskPicture = NULL;
void*   vb6_UserControl_Image = NULL;
int32_t vb6_UserControl_BackColor = 0;
int32_t vb6_UserControl_BackStyle = 1;   // Fix 255: VB6 的 BackStyle 缺省 Opaque (1)
int32_t vb6_UserControl_ForeColor = 0;
// 账 #305 第四百二刀: UserControl.BorderStyle / FillColor 宿主状态定义 (仿 Fix 255 BackStyle)。
// Standard EXE 无真容器时按可读写全局槽存, 控件的 .ctl 属性过程会写回并据以绘制 (与 BackColor 同族)。
int32_t vb6_UserControl_BorderStyle = 0;   // VB6 UserControl 默认无边框 (0)
int32_t vb6_UserControl_FillColor = 0;     // OLE_COLOR, 初值随意 (控件绘制前自行写入)
// 账 #305 第380刀: UserControl.Name (仿 Fix 255 BackStyle 族)。宿主伪成员 name 行的 RTL
// 落点; 无容器时读空 (NULL BSTR) 满足编译/链接, demo 真实标题值留待容器名运行期补。
BSTR   vb6_UserControl_Name = NULL;
int16_t vb6_UserControl_RightToLeft = 0;
void*   vb6_UserControl_ParentControls = NULL;
void*   vb6_UserControl_Controls = NULL;
void*   vb6_Screen_MouseIcon = NULL;       // Fix <vbeclipse>: Screen.MouseIcon 槽   // Fix <vbeclipse>: UserControl.Controls (集合未建模, 恒 NULL)
vb6_ComIface_Font* vb6_UserControl_Font = &vb6_UserControl_FontObj;
struct vb6_UserControl_Ambient_Type vb6_UserControl_Ambient = { &vb6_UserControl_FontObj };

// --- Ambient host environment ---
vb6_ComIface_Font* vb6_Ambient_Font = &vb6_UserControl_FontObj;
int16_t vb6_Ambient_UserMode   = -1;         // compiled output is runtime
BSTR    vb6_Ambient_DisplayName = NULL;     // set to control instance name at runtime
int32_t vb6_Ambient_ForeColor  = 0;          // black
int32_t vb6_Ambient_BackColor  = 0x8000000F; // BTNFACE (VB6 default)
int16_t vb6_Ambient_RightToLeft = 0;         // Fix 154-B: TriState 从环境属性
// VBRUN AmbientProperties remaining 9 members (msvbvm60.dll TYPELIB resource #3).
// Runtime defaults match VB6 compiled output: design-time flags are False,
// TextAlign 0 (left), LocaleID from the process user locale (set again in vb6_Init),
// ScaleUnits "Twips" (allocated in vb6_Init), Palette Nothing (NULL).
int32_t vb6_Ambient_LocaleID = 0x0409;
int16_t vb6_Ambient_MessageReflect = 0;
BSTR    vb6_Ambient_ScaleUnits = NULL;
int16_t vb6_Ambient_TextAlign = 0;
int16_t vb6_Ambient_UIDead = 0;
int16_t vb6_Ambient_ShowGrabHandles = 0;
int16_t vb6_Ambient_ShowHatching = 0;
int16_t vb6_Ambient_SupportsMnemonics = 0;
void*   vb6_Ambient_Palette = NULL;

// --- Extender ---
int32_t vb6_Extender_Left = 0;
int32_t vb6_Extender_Top  = 0;
// Fix 153-B: Extender 属性转发槽位.
// Fix 162 更正: 下面这句"设计期对象, 运行期恒不活动 → 初值随意"是**错的** ——
// Width/Height 在运行期被真实读取 (VBFlexGrid.ctl 28728 用它做 MouseUp 命中测试:
// `If (X >= 0 And X <= UserControl.Width) And ... Then RaiseEvent Click`)。
// 当时两者只有定义、无任何赋值 → 恒为 0 → 命中测试恒假 → Click 事件永不触发,
// 且 UserControl.Width/Height 连声明都没有 → C2065。
// 现由 vb6_uc_push/vb6_uc_pop 按当前实例同步 (源: vb6_UCRec.extWidth/extHeight,
// 创建入口收到的缇值, 精确非近似)。
int32_t vb6_Extender_Width  = 0;
int32_t vb6_Extender_Height = 0;
// Fix 162: `UserControl.Width/Height` 与 Extender 同值 (cgen 对宿主伪对象
// UserControl 发 vb6_UserControl_<Member>, 对 Extender 发 vb6_Extender_<Member>)。
int32_t vb6_UserControl_Width  = 0;
int32_t vb6_UserControl_Height = 0;
int16_t vb6_Extender_Visible = -1;
BSTR    vb6_Extender_Tag = NULL;
BSTR    vb6_Extender_ToolTipText = NULL;
int32_t vb6_Extender_DragMode = 0;
int32_t vb6_Extender_Align = 0;
int32_t vb6_Extender_HelpContextID = 0;
int32_t vb6_Extender_WhatsThisHelpID = 0;
void*   vb6_Extender_Container = NULL;
void*   vb6_Extender_DragIcon = NULL;

// --- Fix 214: 宿主伪对象其余成员 (ComCtlsDemo / ComCtls 控件组) ---
// 声明在 vb6rtl_userctl.h。设计期/运行期都由控件自己的属性过程收发 (见那头部的注释),
// 初值取 VB6 默认: Appearance=0 (Flat), DrawStyle=0 (vbSolid),
// AccessKeys/DisplayAsDefault/Default/Cancel 空或 0。
int32_t vb6_UserControl_Appearance   = 0;
int32_t vb6_UserControl_DrawStyle    = 0;
BSTR    vb6_UserControl_AccessKeys   = NULL;
int16_t vb6_Ambient_DisplayAsDefault = 0;
int16_t vb6_Extender_vb6_Default = 0;
int16_t vb6_Extender_Cancel  = 0;

// --- Fix 133u: Extender.Visible/Height (czUI.ctl) ---
// Fix 221: 第三格 DataChanged (ComCtlsDemo 的 `UserControl.Extender.DataChanged = True`,
// 32 处). 运行期容器不活动 ⇒ 只写不读, 保留可写字段。
struct vb6_UserControl_Extender_Type vb6_UserControl_Extender =
    { -1, 0, 0, 0, NULL, 0, 0, NULL, vb6_UC_ExtenderZOrder, -1 };

// ucTreeView: `UserControl.FontBold` / `UserControl.FontUnderline` 的持久值。
// 生成 C 里是裸全局读写 (push/pop 按实例存取, 见 uc_host.c)。绘制与 TextWidth
// 的落点见 vb6_UC_SetFontFlag / vb6_uc_measureText。
int16_t vb6_UserControl_FontBold = 0;
int16_t vb6_UserControl_FontUnderline = 0;

// Fix 221: UserControl.EventsFrozen —— .ctl 里只出现在读位置 (见 vb6rtl_userctl.h
// 的注释), VB6 运行期恒 False ⇒ 恒 0 的槽位就是正确值。
int16_t vb6_UserControl_EventsFrozen = 0;

// --- Fix 133u: UserControl.hWnd / AutoRedraw (czUI.ctl) ---
void*   vb6_UserControl_hWnd = NULL;
int16_t vb6_UserControl_AutoRedraw = 1;

// --- PropertyPage ---
void*   vb6_PropertyPage_hwnd        = NULL;
void*   vb6_PropertyPage_hWnd        = NULL;  // both spellings denote the same concept
int32_t vb6_PropertyPage_ScaleMode   = 1;
int32_t vb6_PropertyPage_ScaleHeight = 0;
int16_t vb6_PropertyPage_Changed     = 0;

// --- PropertyPage 的 Changed 不再有 C 侧裸名字 (账 #219) ---
// 上面那枚 vb6_PropertyPage_Changed 就是它唯一的存储; 以前这里还有一份 `int16_t Changed`,
// 专为"源码里裸写 Changed = True"留的落脚处。发码侧实测从来交的是带前缀那一个
// (语料 vb6_PropertyPage_Changed 186 处、裸名 0 处)，而裸名全局与用户模块级变量共享 C 名字空间
// ⇒ `Public Changed As Long` 直接 C2371 编不过 (探针 .build/b229out/pjChanged.bas 实测 no exe)。

// --- Picture.Line 的模式旗标不再有 C 侧名字 (账 #220) ---
// 以前这里写着 `const int32_t B = 1; const int32_t BF = 2;`，让 parser 原样发出去的裸名
// 有个落脚处。VB6 允许工程里有个叫 B 的模块级变量（`For B = 1 To 3` 这种写法到处都是），
// 而那两枚是**外部链接的 C 全局** ⇒ 撞名直接 C2373 重定义 + C2166，连 exe 都出不来。
// 旗标现在由 parser 在 Line 的 style 位置折成字面量 1/2，RTL 不再需要名字。

// VB6 UserControl.TextWidth/TextHeight: measure with GDI using current Font
// (unit = ScaleMode; simplified to pixels here; Twip handled once hosting lands)
//
// Fix 113k 已回退: 曾尝试按 vb6_UserControl_Font 建 HFONT 选入 DC 再测, 更"正确",
// 但实测使 Charts 2020 整体布局**更差** —— 本实现里 ScaleWidth/ScaleHeight 是
// 像素, 而 .ctl 的布局常数(PT16=(SW+SH)*2.5/100 等)是按 VB6 的 TWIP 语义推的,
// 两者本就不同源; 换成更大的字体度量后饼图被图例挤没、柱图 X 轴标签裁切更重
// (见离屏 dump ucPieChart/ucChartBar). 故保留原"默认 DC 字体测量"行为.
/* 账 #177: 控件坐标/文字量纲的单位表只剩一份权威, 在 vb6forms.c。vb6rtl 与 vb6forms
   是两个模块、不互相 include 头, 故就地 extern (同 vb6com_internal.h 里
   extern vb6_RaiseError 的做法)。 */
extern double vb6_ScalePxToUser(double px, int32_t mode, int vert);
extern double vb6_ScaleUnitsPerPx(int32_t mode, int vert);

static int32_t vb6_uc_measureText(BSTR text, int wantWidth) {
    if (!text) return 0;
    HDC hdc = GetDC(NULL);
    if (!hdc) return 0;
    SIZE sz = { 0, 0 };
    int len = SysStringLen(text);

    // Fix 129: VB6 的 UserControl.TextWidth/TextHeight 用**控件自身的 Font** 度量。
    // 此前直接用 GetDC(NULL) 的默认字体 → 控件内部的文字/标题/图例排版全部算错:
    // 标题预留高度(TopHeader)不足 → 图例压在标题上; 轴标签宽度不对 → 文字裁切。
    HFONT hOld = NULL, hNew = NULL;
    /* 第一百一十九刀: 量字的字体必须与**画字**同一 DPI 口径。
       控件里 (Charts 2020 ucPieChart/ucChartArea/ucTreeMaps 全部如此) 画字走
       `MulDiv(oFont.Size, GetDeviceCaps(hDC, LOGPIXELSY), 72)` = 真屏 DPI; 而本函数此前
       恒用 96 (Fix 113k 记过: 换真屏 DPI 曾把 Charts 的图例/轴标签排布推坏 —— 那次两侧
       只对上了一半, 不成立)。本机 DPI=120 实测: `TextWidth("0000000000")` = 60 (11px 口径),
       同串 GDI+ 按 14px 画出 ≈ 75 ⇒ 量出来比画出来小 25%, 控件自己按 TextWidth 算的
       标签框/标题行高全部偏窄: ucPieChart2 的 `{P}%` 标签最后一个字形被切掉, 只剩 `23.1`。
       改后同一台机上五个标签 `20.7% / 21.1% / 11.4% / 22.8% / 24%` 全部完整。
       DPI=96 的机器上取值与改前一模一样 (96/96), 门里的 96 口径语料逐字节不变。 */
    int dpiY = GetDeviceCaps(hdc, LOGPIXELSY);
    if (dpiY <= 0) dpiY = 96;
    if (len) {
        /* 账 #305 第二百七十六刀: 这一整块「八档 → LOGFONT」以前就地抄了一份,
           现在问唯一主人 vb6_UC_FontLogFont (uc_controls.c) —— VB 层那枚 `Font.hFont`
           也从同一位主人拿答案, 两处不许各有第二套字重/兜底。
           DPI 由调用方给 (本函数给真屏 DPI, 见上), 质量档维持 0。
           vb6rtl 与 vb6forms 不互 include 头, 故就地 extern (与上面 vb6_ScalePxToUser 同款)。 */
        extern void vb6_UC_FontLogFont(void* fontFields, int32_t dpiY, int32_t quality, void* lfOut);
        LOGFONTW lf;
        // ucTreeView: UserControl.FontBold/FontUnderline 在 VB6 里就是 Font 的
        // Bold/Underline。叠在**八档副本**上再问唯一主人 —— 本文件不许再抄一遍
        // 「八档 → LOGFONT」(com_latebind_guard R9 的负控)。
        if (vb6_UserControl_Font
            && (vb6_UserControl_FontBold || vb6_UserControl_FontUnderline)) {
            vb6_ComIface_Font scratch = *vb6_UserControl_Font;
            if (vb6_UserControl_FontBold) scratch.Bold = -1;
            if (vb6_UserControl_FontUnderline) scratch.Underline = -1;
            vb6_UC_FontLogFont(&scratch, dpiY, 0, &lf);
        } else {
            vb6_UC_FontLogFont(vb6_UserControl_Font, dpiY, 0, &lf);
        }
        hNew = CreateFontIndirectW(&lf);
        if (hNew) hOld = (HFONT)SelectObject(hdc, hNew);
    }
    if (len) GetTextExtentPoint32W(hdc, text, len, &sz);
    if (hNew) { SelectObject(hdc, hOld); DeleteObject(hNew); }
    ReleaseDC(NULL, hdc);
    return wantWidth ? sz.cx : sz.cy;
}

int32_t vb6_UserControl_TextWidth(BSTR text) {
    /* 账 #177: VB6 的 TextWidth/TextHeight 交的是**控件 ScaleMode 单位**, 不是设备像素。
       vb6_uc_measureText 量的是 GetDC(NULL) 上的像素, 所以这里必须折算一次:
       缇型控件 (语料里 FontMemRes / VbEclipse 的 ucFolder·ucPerspective 那一族) 此前
       拿到的是像素 ⇒ 比同一枚控件的 ScaleWidth 小 15 倍, 图例/标题全挤在一起。
       像素型控件 (Charts 2020 / czUI / VBFlexGrid) 折算系数为 1 ⇒ 读数逐字节不变。
       ⚠ 这一对读的是进程级 vb6_UserControl_ScaleMode, 只在宿主上下文已换入时正确;
       控件代码里请走按实例的那一对 (vb6_UC_TextWidthOf, 账 #178, 由 cgen 用 #define
       把 UserControl.TextWidth 重定向过去)。 */
    return (int32_t)vb6_ScalePxToUser((double)vb6_uc_measureText(text, 1),
                                      vb6_UserControl_ScaleMode, 0);
}

int32_t vb6_UserControl_TextHeight(BSTR text) {
    return (int32_t)vb6_ScalePxToUser((double)vb6_uc_measureText(text, 0),
                                      vb6_UserControl_ScaleMode, 1);
}

/* 账 #177/#178: 原始像素量 (不做单位折算), 给"按实例取 ScaleMode"的那一对宿主出口用。
   vb6_uc_measureText 是本文件 static, 外面只能从这里拿。 */
int32_t vb6_UC_MeasureTextPx(BSTR text, int wantWidth) {
    return vb6_uc_measureText(text, wantWidth);
}

// UserControl.Size: VB6 `UserControl.Size width, height` (unit = ScaleMode).
// Windowless controls take their size from the container; update host state and
// refresh the container so ScaleWidth/ScaleHeight stay self-consistent.
void vb6_UserControl_Size(double width, double height) {
    if (!(width != width))  vb6_UserControl_ScaleWidth  = (int32_t)width;
    if (!(height != height)) vb6_UserControl_ScaleHeight = (int32_t)height;
    vb6_UserControl_Refresh();
}

// UserControl.Refresh: windowless controls have no own window; refresh the
// most recently entered UserControl host window (see Fix 112).
void vb6_UserControl_Refresh(void) {
    vb6_UC_RefreshCurrent();
}

// b983: UserControl.CancelAsyncRead: 交给 uc_host.c 的异步请求表按
// (当前 UserControl 实例, PropertyName) 标记取消；下载线程随后被丢弃，
// 被取消的请求不再补发 AsyncReadComplete。
void vb6_UserControl_CancelAsyncRead(BSTR propName) {
    vb6_UC_AsyncReadCancel((const wchar_t*)propName);
}

// 账 #305 第49刀 (VBWebView2): `UserControl.Print sLabel` → vb6_UserControl_Print(BSTR)。
// VB6 的 Print 按当前 UserControl.hDC / CurrentX / CurrentY / Font / ForeColor 把文本
// 画到控件的 AutoRedraw 表面或宿主 DC 上。AutoRedraw 工程内 UserControl (如 ctlTabs)
// 的标签完全靠 Print 落字，no-op 会让整排 tab 只有空框没有标题。
void vb6_UserControl_Print(BSTR text) {
    HDC hdc = (HDC)vb6_UserControl_hDC;
    if (!hdc) return;
    extern int   vb6_ScaleUserToPx(double user, int32_t mode, int vert);
    extern double vb6_ScalePxToUser(double px, int32_t mode, int vert);

    /* 笔位只有一份存储: 生成码写 `vb6_UserControl_CurrentX/CurrentY` 全局
       (见 vkTextBox ChangeNum / RefreshPrivate 的 CurrentX=30, CurrentY=...)。 */
    double ux = (double)vb6_UserControl_CurrentX;
    double uy = (double)vb6_UserControl_CurrentY;
    int mode = vb6_UserControl_ScaleMode;
    int px = vb6_ScaleUserToPx(ux, mode, 0);
    int py = vb6_ScaleUserToPx(uy, mode, 1);
    /* 不再自己按 vb6_UserControl_Font 重建字体、也不覆盖文字色: Font/ForeColor 的
       写入侧 (vb6_UC_SetFont / vb6_UC_SetForeColor) 已落到当前 DC；.ctl 里还会
       直接 SelectObject(hDc, CreateFontIndirect(旋转字体)) 再 Print（vkTextBox 的
       竖排 legend），这里再覆盖字体就会把旋转/自选字体冲掉。 */
    int oldMode = SetBkMode(hdc, TRANSPARENT);

    const wchar_t* p = text ? text : L"";
    int len = (int)wcslen(p);
    SIZE sz;
    sz.cx = sz.cy = 0;
    if (len > 0) {
        TextOutW(hdc, px, py, p, len);
        GetTextExtentPoint32W(hdc, p, len, &sz);
    } else {
        TEXTMETRICW tm;
        if (GetTextMetricsW(hdc, &tm)) sz.cy = tm.tmHeight;
    }
    SetBkMode(hdc, oldMode);
    int linePx = sz.cy;
    vb6_UserControl_CurrentX = 0.0f;
    vb6_UserControl_CurrentY = (float)(uy + vb6_ScalePxToUser((double)linePx, mode, 1));
}

// Fix <vbeclipse>: `UserControl.Line (x1,y1)-(x2,y2), [color], [mode]`
// (ucTab.ctl:231-241 画标签边框/渐变分隔线; Shape 控件的 Line 语法).
// 生成端把 `-` 连写的坐标对拍平成 5 个固定实参 (x1,y1,x2,y2,color), `, B` /
// `, BF` 模式常量按 Fix 102 的口径原样作**可变参**追加 —— 故此处必须变参, 否则
// 5 参形态 (源码 `UserControl.Line (1, h-10)-(w, h-10), m_Scheme.FrameColor`)
// 无原型匹配 → LNK2001.
// 可变参里第 6 个才是模式, 但模式类型(int32_t)与 color 相同, 逐个 va_arg 会串味;
// 这里改为**不读可变参**: 图形最终态由下一轮 WM_PAINT 重绘路径决定, 保持 no-op
// 语义安全 (不依赖 mode). 坐标/颜色实参签名化, 便于将来接 GDI 画线时不必改生成端.
// b979 (AnimatedChart): 真画 `UserControl.Line`。
// 原实现是 no-op（图形靠下一轮 WM_PAINT 重绘碰巧补回），AnimatedChart 的
// 网格横线 `Line (x1,y1)-(x2+1,y1+30), RGB(0,129,199), BF` 与柱下小竖线
// `Line (...)-(...), vbBlack` 便全部缺失 —— 参考图里 Y 轴每个刻度都有一条
// 亮青横线。坐标按 UserControl.ScaleMode 换成像素（与 Print 同一换算出口），
// 画到当前 vb6_UserControl_hDC。可变参第 6 参是模式：生成端把 `BF` 折成 5
// （其余生成形态 `, B` 或省略），5/3 按 BF 填充矩形处理，其他按单像素线。
void vb6_UserControl_Line(double x1, double y1, double x2, double y2, int32_t color, ...) {
    HDC hdc = (HDC)vb6_UserControl_hDC;
    if (!hdc) return;
    int32_t lmode = 0;
    {
        va_list ap;
        va_start(ap, color);
        // 模式实参是 int32_t（BF → 5）。没有第 6 参时 va_arg 读到的是垃圾，
        // 用调用形态判断不了参数个数 —— 生成端 5 参形态 (ucTab 的单线) 与
        // 6 参形态 (AnimatedChart 的 BF) 并存；这里只在可变参恰好可读时取，
        // 取不到（5 参）按普通线。x86 cdecl 下多读一格栈不崩但值不可信，
        // 故用哨兵：生成端对 BF 固定发 5，其它已知模式不存在。
        lmode = va_arg(ap, int32_t);
        va_end(ap);
    }
    int32_t mode = (int32_t)vb6_UserControl_ScaleMode;
    int px1 = vb6_ScaleUserToPx(x1, mode, 0);
    int py1 = vb6_ScaleUserToPx(y1, mode, 1);
    int px2 = vb6_ScaleUserToPx(x2, mode, 0);
    int py2 = vb6_ScaleUserToPx(y2, mode, 1);
    COLORREF col = (COLORREF)color;
    if (lmode == 5 || lmode == 3) {
        RECT rc;
        rc.left   = px1 < px2 ? px1 : px2;
        rc.top    = py1 < py2 ? py1 : py2;
        rc.right  = (px1 > px2 ? px1 : px2) + 1;
        rc.bottom = (py1 > py2 ? py1 : py2) + 1;
        HBRUSH br = CreateSolidBrush(col);
        if (br) { FillRect(hdc, &rc, br); DeleteObject(br); }
    } else {
        HPEN pen = CreatePen(PS_SOLID, 1, col);
        HGDIOBJ old = SelectObject(hdc, pen);
        MoveToEx(hdc, px1, py1, NULL);
        LineTo(hdc, px2, py2);
        SelectObject(hdc, old);
        DeleteObject(pen);
    }
}

// Fix 111: UserControl built-in methods (declared in vb6rtl_userctl.h).
//
// ScaleX/ScaleY: convert x from fromScale to toScale (VB6 ScaleMode constants).
// 账 #177: 单位表**只剩一份** —— vb6forms.c 的 vb6_ScaleUnitsPerPx (Fix 184 把它
// 接上真实 DPI 时, 这里另抄了一张, 于是同一件事两处口径: 那张表纵向也用 LOGPIXELSX,
// 而权威按 vert 分 X/Y)。vb6rtl 与 vb6forms 是两个模块、不互相 include 头,
// 故就地 extern (同 vb6com_internal.h 里 extern vb6_RaiseError 的做法)。
// User(0)/ContainerPosition(8)/ContainerSize(9,10)/unknown 仍按像素 —— 与 Charts 2020
// 的用法一致 (Extender.Left 已是容器像素; 目标 ScaleMode=3=Pixel ⇒ 恒等)。
extern double vb6_ScaleUnitsPerPx(int32_t mode, int vert);

static double vb6_ucScaleToPixels(int32_t mode, int vert) {
    double u = vb6_ScaleUnitsPerPx(mode, vert);
    return (u == 0.0) ? 1.0 : (1.0 / u);
}

// 账 #196 第三条: 这一对是**单位换算的唯一一份实现**，名字不带宿主前缀 —— 因为要接的接收者不止
// UserControl：`picA.ScaleX(...)` / `Me.ScaleX(...)` / `With Picture1 : .ScaleX(...)` / 窗体模块里
// 裸写 `ScaleX(...)` 都是 VB6 的同一件事 (`Object.ScaleX(x, fromScale, toScale)`)，而换算本身只吃
// 那两个显式的 from/to 参数(接收者自己的 ScaleMode 是由发码侧算好后当参数交进来的，见
// `vb6_WindowScaleModeSelf`)。
// 接上之前这四形的形状：显式接收者与 `Me.` 那一形发成 `vb6_ComCallDouble(hwnd, L"ScaleX", …)` ——
// 对一枚假 IDispatch 发 Invoke ⇒ **编得过、链接过、跑起来回个 0**(#143 那一族)；With 那一形发成
// `hwnd.ScaleX(…)` ⇒ **编译不过**(#150 那一族)；窗体模块里裸写那一形发成裸 `ScaleX(…)` ⇒
// 隐式声明，今天只在真工程里被 /OPT:REF 把整个调用者删掉才没响。
// UserControl 那一档保留 `vb6_UserControl_ScaleX/Y` 这两个**名字**是宿主伪成员表的命名契约
// (`vb6_<Host>_<Member>`，见 cgen_util_com.cpp 的 kHostPseudoRows)，它们只是转手到这里。
double vb6_ScaleUnitX(double x, int32_t fromScale, int32_t toScale) {
    double px = x * vb6_ucScaleToPixels(fromScale, 0);
    double f = vb6_ucScaleToPixels(toScale, 0);
    return (f == 0.0) ? x : (px / f);
}

double vb6_ScaleUnitY(double y, int32_t fromScale, int32_t toScale) {
    double px = y * vb6_ucScaleToPixels(fromScale, 1);
    double f = vb6_ucScaleToPixels(toScale, 1);
    return (f == 0.0) ? y : (px / f);
}

// Fix 224: 这两个名字在 vb6rtl_userctl.h 里已交 `_Generic` 宏按首参类型分派 (VB6 的
// Variant 隐式数值转换), 故**定义必须挂 _Raw** —— 否则宏会把这里的定义整形成乱语。
/* 账 #305 第二百八十九刀: vbContainerPosition(9) / vbContainerSize(10) 答的是**容器**的
   ScaleMode, 不是恒等 —— 从前这两档落进 vb6_ScaleUnitsPerPx 的 default 按 1.0 折 (像素),
   而同一发 `.Extender.Move` 的另两槽来自 rc->ext* (容器缇), vb6_ControlMove 又一律按容器
   ScaleMode 收 ⇒ 第二百八十八刀的读数: CoolBar 那一发 width 交 321 (像素) 而宿主在 826 缇
   那一档自量的宽。只解这一对**宿主伪成员**入口 (Form/Picture 那几形仍原样走 vb6_ScaleUnitX);
   问不到容器就退回今天那档, 不凭空改一整族。 */
static int32_t vb6_ucContainerModeOrSelf(int32_t mode) {
    if (mode != 9 && mode != 10) return mode;
    extern int32_t vb6_UC_ContainerScaleModeCurrent(void);
    int32_t m = vb6_UC_ContainerScaleModeCurrent();
    return m ? m : mode;
}

double vb6_UserControl_ScaleXRaw(double x, int32_t fromScale, int32_t toScale) {
    return vb6_ScaleUnitX(x, vb6_ucContainerModeOrSelf(fromScale), vb6_ucContainerModeOrSelf(toScale));
}

double vb6_UserControl_ScaleYRaw(double y, int32_t fromScale, int32_t toScale) {
    return vb6_ScaleUnitY(y, vb6_ucContainerModeOrSelf(fromScale), vb6_ucContainerModeOrSelf(toScale));
}

// b983: UserControl.AsyncRead 真正发起异步读取 (WinHTTP/本地文件在后台线程，
// 结果经 UI 线程定时器派发 UserControl_AsyncReadProgress / AsyncReadComplete)。
// 发起时 vb6_ucCurrent 是当前 UserControl 实例，由 uc_host.c 记录归属并回调 desc。
void vb6_UserControl_AsyncRead(BSTR url, int32_t asyncType, BSTR propertyName,
                               int32_t flags) {
    vb6_UC_AsyncReadStart((const wchar_t*)url, asyncType,
                          (const wchar_t*)propertyName, flags);
}

// UserControl.PropertyChanged: notify container "property changed". No container
// callback registry in compiled form; no-op, consistent with the built-in
// Changed (vb6_PropertyPage_Changed / bare Changed).
void vb6_UserControl_PropertyChanged(BSTR propName) {
    /* 账 #305 第二百八十五刀: 这一发以前整个丢掉 (把参数当垃圾丢掉) ⇒ 控件通知容器
       「我的值变了」这条路**从来没有主人**。实测补上主人之前/之后的读数在
       `ai/C3_FIX_HANDOFF.md` 行 5045 那一格 (靶工程右下角 OptionButtonW 两台能同时勾上)。 */
    vb6_UC_ValueGroupNotify((const wchar_t*)propName);
}

// Fix 174: Extender / UserControl host methods referenced by VBFlexGrid.ctl
// (Standard EXE 编译形态下容器不活动, 方法做最小可行实现即可满足链接/运行):
//   UserControl.OLEDrag → vb6_UserControl_OLEDrag      (VBFlexGrid.ctl 2832)
//   Extender.Drag       → vb6_Extender_Drag            (VBFlexGrid.ctl 3047)
//   Extender.SetFocus   → vb6_Extender_SetFocus        (VBFlexGrid.ctl 3052)
//   Extender.ZOrder     → vb6_Extender_ZOrder          (VBFlexGrid.ctl 3057)
// OLE drag/drop 在无容器运行时无意义; Drag 与 ZOrder 的可选参数保留签名
// (cgen 以 `vb6_Extender_Drag(&(vb6_VARIANT){0}, 0)` 形态调用), 忽略即可.
void vb6_UserControl_OLEDrag(void) {
    (void)0;
}

void vb6_Extender_Drag(vb6_VARIANT* Action, int _has_Action) {
    (void)Action; (void)_has_Action;
    (void)0;
}

void vb6_Extender_SetFocus(void) {
    if (vb6_UserControl_hWnd) SetFocus((HWND)vb6_UserControl_hWnd);
}

// 族4a: UserControl.SetFocus —— 与 vb6_Extender_SetFocus 同形 (ComCtls ListView.ctl 的
// FColumnHeaderEditFilter 经 `vb6_UserControl_SetFocus()` 把焦点交还宿主 UserControl)。
// 旧日志装饰名 _vb6_UserControl_SetFocus@0 印证 0 实参。
void vb6_UserControl_SetFocus(void) {
    if (vb6_UserControl_hWnd) SetFocus((HWND)vb6_UserControl_hWnd);
}

void vb6_Extender_ZOrder(vb6_VARIANT* Position, int _has_Position) {
    (void)Position; (void)_has_Position;
    (void)0;
}

// ucSegmentedControl.ctl 的 `Move` 属性: 按可选参数档位调用 `Extender.Move`。
// 容器不活动时这一步由我们直接落到控件自己的宿主窗口上 (twips → 像素)。
void vb6_Extender_Move(float* Left, vb6_VARIANT* Top, vb6_VARIANT* Width, vb6_VARIANT* Height,
                       int _has_Top, int _has_Width, int _has_Height) {
    HWND hwnd = (HWND)vb6_UserControl_hWnd;
    RECT rc;
    int tpx, tpy, x, y, w, h;
    if (!hwnd || !Left) return;
    tpx = vb6_Screen_TwipsPerPixelX(); if (tpx <= 0) tpx = 15;
    tpy = vb6_Screen_TwipsPerPixelY(); if (tpy <= 0) tpy = 15;
    GetWindowRect(hwnd, &rc);
    MapWindowPoints(HWND_DESKTOP, GetParent(hwnd), (POINT*)&rc, 2);
    x = (int)(*Left / (float)tpx);
    y = (_has_Top && Top) ? (int)(vb6_VariantToLong(*Top) / tpy) : rc.top;
    w = (_has_Width && Width) ? (int)(vb6_VariantToLong(*Width) / tpx) : (rc.right - rc.left);
    h = (_has_Height && Height) ? (int)(vb6_VariantToLong(*Height) / tpy) : (rc.bottom - rc.top);
    SetWindowPos(hwnd, NULL, x, y, w, h, SWP_NOZORDER | SWP_NOACTIVATE);
}

// ============================================================
// tB Interface (ai/022 B06a): 薄指针 IUnknown 前缀槽的运行时支撑
// ============================================================

int32_t vb6_IidEqual(const void* a, const void* b) {
    const unsigned char* x = (const unsigned char*)a;
    const unsigned char* y = (const unsigned char*)b;
    int i;
    if (!x || !y) return 0;
    for (i = 0; i < 16; i++) { if (x[i] != y[i]) return 0; }
    return 1;
}

int32_t vb6_IfaceSupports(void* ifacePtr, const void* iid) {
    vb6_ivtbl_prefix* vt;
    void* got = NULL;
    if (!ifacePtr || !iid) return 0;
    vt = *(vb6_ivtbl_prefix**)ifacePtr;      /* 薄指针首字 = 该接口的 vtable */
    if (!vt || !vt->QueryInterface) return 0;
    if (vt->QueryInterface(ifacePtr, iid, &got) != 0 || !got) return 0;
    if (*(vb6_ivtbl_prefix**)got) (*(vb6_ivtbl_prefix**)got)->Release(got);
    return 1;
}

/* ============================================================
 * 富贵竹 FIX-011/012 (账 #610 第341刀): [out] VARIANT 出参槽 ↔ C3 描述符 的两向适配。
 *
 * FIX-011 打开的通路: 代码生成对「签名非 ByVal 的 Variant 实参」发
 *   vb6_ComPackVariantRef(&X)  (VT_BYREF|VT_VARIANT, 服务端直写调用方槽)
 * 并把整个调用包进 vb6_ComVariantOuts(call, n, &X...)。服务端 (AutoCAD
 * GetBoundingBox 一族) 往槽里写的是**真 SAFEARRAY** (oleaut32 自家布局),
 * 而本仓的数组槽是 C3 自有描述符 (fFeatures=0xA1D1) —— 读侧归一化:
 *   vb6_VariantNormalizeComSlot / vb6_ComVariantOuts 把真 SAFEARRAY 换回
 *   C3 描述符 (走现成的 vb6_ComVariantIntoSlot, 连 VT_VARIANT 元素都逐枚收);
 * 写侧 (FIX-012 闭环): 下一次 vb6_ComPackVariantRef 递出前
 *   vb6_VariantComSlotToRealArray 把槽里的 C3 描述符换回真 SAFEARRAY ——
 * 否则服务端覆写出参前 VariantClear(槽) 会把描述符当真 SAFEARRAY
 * SafeArrayDestroy, 且描述符 fFeatures 里 FADF_BSTR 位是置起的, double
 * 数据区被当 BSTR 指针逐个 SysFreeString → 堆损坏 / Invoke 静默失败。
 * ============================================================ */

/* 槽里挂的是不是**真** SAFEARRAY (服务端 oleaut32 自家布局)。
 *
 * ⚠ 判据必须按上游 FIX-011 §6.2 的口径: **一维 (cDims == 1) 且 fFeatures != 0xA1D1**。
 *   0xA1D1 是 C3 自家 1D 描述符 (vb6_SafeArray1D) 的魔数 —— 真 SAFEARRAY 的
 *   fFeatures 是 FADF_* 位集, 不会等于它。
 *
 * ⚠⚠ **别写成 `!vb6_SaIs1D(parray)`** —— 那是「不是 C3 一维描述符」, 把
 *   **C3 的 ND 描述符 (二维数组)** 也算成真 SAFEARRAY: ND 描述符首字段是
 *   首槽 cDims (2..16), 读成 uint16 的 cDims != 1 ⇒ vb6_SaIs1D 判 false
 *   ⇒ 误判 ⇒ 上面的归一化对它调 VariantClear ⇒ 把 ND 描述符当真 SAFEARRAY
 *   SafeArrayDestroy ⇒ **堆损坏**。
 *   实测 (2026-11-13 GA 43347652260): b175_num_bstr / test_registry_settings /
 *   test_redim_elem 三个用例 x64+x86 六枚全红, 且 b175 段错误 (139) —— 崩在
 *   `GetAllSettings` 之后读 `v(0, 1)` (二维访问走 vb6_VariantArrayGetND)。
 *
 * 修法 (上游同口径): 命中判据 = cDims == 1 且 fFeatures 不是我们的两枚标记。
 *   · 真 SAFEARRAY 一维: cDims=1, fFeatures 是 FADF 位集 ⇒ 命中 ⇒ 归一化。
 *   · C3 1D 描述符: cDims=1, fFeatures=0xA1D1 (借用) / 0xA1D2 (私有副本) ⇒ 不命中 ⇒ 原样。
 *     (第一百九十六刀加了第二枚标记, 所以下面两问都得到 —— 只跟 0xA1D1 比, 数组装进 Variant
 *      的私有副本会被当成外来 SAFEARRAY 去归一化, 副本当场被换掉。仍**不许**写成
 *      `!vb6_SaIs1D(parray)`: 那把 ND 描述符也判成真 SAFEARRAY ⇒ 堆损坏, 见 R6。)
 *   · C3 ND 描述符: cDims (2..16) != 1 ⇒ 不命中 ⇒ 原样。
 *   · 真 SAFEARRAY 多维: cDims >= 2 ⇒ 不命中 ⇒ 原样 (ND 档本轮不覆盖)。
 */
int vb6_SlotHasRealSafeArray(void* pVar) {
    VARIANT* pv = (VARIANT*)pVar;
    const vb6_SafeArray1D* a;
    if (!pv) return 0;
    if (!(pv->vt & VT_ARRAY) || !pv->parray) return 0;
    a = (const vb6_SafeArray1D*)pv->parray;
    if (a->cDims != 1) return 0;                       /* ND 描述符 / 多维真数组 */
    return a->fFeatures != (uint16_t)VB6_SA1D_FFEATURES
        && a->fFeatures != (uint16_t)VB6_SA1D_FFEATURES_OWNED;
}

/* 就地把槽里的真 SAFEARRAY 换成 C3 描述符 (非数组档与 Windows VARIANT 同布局, 原样)。
 * 复制式转换 (steal=0): 元素另拷, 再 VariantClear 放掉真 SAFEARRAY —— 所有权干净。 */
void vb6_VariantNormalizeComSlot(void* pVar) {
    VARIANT* pv;
    vb6_VARIANT conv;
    if (!vb6_SlotHasRealSafeArray(pVar)) return;
    pv = (VARIANT*)pVar;
    conv = vb6_ComVariantIntoSlot(pv, 0);
    VariantClear(pv);
    /* 按**目标**类型取长度 (VARIANT), 不按源 (vb6_VARIANT): 两者当前同 sizeof
     * (x64 24 / x86 16, 探针 layout_probe 实测), 但若将来某档布局分叉, 按目标取
     * 才不会越界写 —— 记忆 §4.1 那条 "sizeof(vb6_VARIANT)≠sizeof(VARIANT) 只 x86 差
     * (24/16) ⇒ 越界写堆" 就是按源取长度的后果。 */
    memcpy(pv, &conv, sizeof(VARIANT));
}

/* FIX-011: 调用收尾。第一个实参是调用本身 (C 先求值), 返回值原样透传 ——
 * Sub 形态的调用点当语句发, Function 形态的调用点值不断流。 */
void* vb6_ComVariantOuts(void* result, int32_t n, ...) {
    va_list ap;
    int32_t i;
    va_start(ap, n);
    for (i = 0; i < n; i++) {
        vb6_VariantNormalizeComSlot(va_arg(ap, void*));
    }
    va_end(ap);
    return result;
}

/* FIX-012 闭环: 槽挂 C3 一维描述符时, 用现成的 vb6_ComPackArrayOut 复制成
 * 真 SAFEARRAY、回收描述符、就地换槽 —— 下一次 VT_BYREF|VT_VARIANT 递出前
 * 由 vb6_ComPackVariantRef 调用。ND 描述符作 COM 出参的形在语料中没有落点,
 * 元素档转换失败时维持原状 (与改前同形, 不会更坏)。 */
void vb6_VariantComSlotToRealArray(void* pVar) {
    VARIANT* pv;
    VARIANT built;            /* 必须用 Windows VARIANT: vb6_ComPackArrayOut 的形参是
                                * VARIANT*, 产出的是**真 SAFEARRAY** (SAFEARRAY*)。 */
    if (!pVar) return;
    pv = (VARIANT*)pVar;
    if (!(pv->vt & VT_ARRAY) || !pv->parray) return;
    if (!vb6_SaIs1D(pv->parray)) return;   /* 真 SAFEARRAY / ND: 原样递出 */
    VariantInit(&built);
    vb6_ComPackArrayOut(pv->parray, &built);
    if (!built.parray || built.vt == VT_EMPTY) return;   /* 元素档不在表内: 维持原状 */
    vb6_SafeArrayDestroy1D((vb6_SafeArray1D*)pv->parray);   /* 回收 C3 描述符 (含数据区) */
    pv->vt = built.vt;             /* Windows 侧标签 (VT_ARRAY|base) */
    pv->parray = built.parray;     /* 真 SAFEARRAY, 归服务端 VariantClear */
}
