// vb6forms_imagelist.c — VB6 ImageList 控件 (ai/内置控件/ImageList 控件.md)
//
// 复刻口径: 用 comctl32 的 ImageList_* API 复刻 VB6 ImageList 的等价行为,
// **不加载 mscomctl.ocx** (本机未注册, 且 32 位 inproc OCX 无法进 x64 进程)。
//
// 属性表 (照文档全量实现):
//   ListImages              图像集合 (ListImage 成员: Index / Key / Picture)
//   ImageWidth/ImageHeight  图像尺寸, 由第一张加入的图决定
// 方法:
//   ListImages.Add([index], [key], [picture])
//   ListImages.Remove(index 或 key)
//   ListImages.Clear
// 事件: 无 (纯数据容器) → 不做 WndProc 子类化。
//
// 实现要点:
//   - 存的是**真 HIMAGELIST**, 后续控件可直接喂给 TreeView_SetImageList /
//     ListView_SetImageList / SendMessage(TB_SETIMAGELIST) 等 —— 这才是"替代 OCX"的意义。
//   - comctl32 顺序语义与 VB6 一致:**第一张加入的图定尺寸**, 之后加入的被拉伸。
//   - VB6 的 Key 是字符串索引, comctl32 只认下标 → 额外维护一份平行 key 表,
//     下标与 comctl32 的图像下标严格同步 (Add 插到中间 / Remove 后同步搬动)。
//   - ImageList 无窗口, 生成的 C 里它就是个 void* 槽 (沿用 vb6_com_<Name> 那个变量名),
//     由 vb6_ImageList_Create 在**调用前** malloc, 之后各函数直接拿这个指针用,
//     **不走 SetPropW** —— 槽里放的不是一个 HWND, 拿它当 HWND 用纯属自欺。

#ifdef _WIN32
#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <windows.h>
#include <commctrl.h>
#endif

#include "vb6forms.h"
#include "vb6forms_internal.h"
#include "vb6rtl_bstr.h"
#include "vb6rtl_variant.h"     /* vb6_VARIANT (vb6rtl_class_com.h 也吃它, 先来一步) */
#include "vb6rtl_class_com.h"   /* vb6_LoadPictureEx / vb6_PictureHandleOf / vb6_ReleasePicture */
#include <oleauto.h>   /* BSTR /_sysfree_string 等 */
#include <olectl.h>    /* IPicture, OleLoadPicture, OLE_HANDLE */

#ifdef _WIN32

// ===================== ImageList 实例 =====================
// 除了 comctl32 的下标, 每张图还挂两样 VB6 语义的东西: Key (字符串索引) 和它背后
// **活着的 IPicture** (VB6 的 ListImage.Picture)。两者都 0 基、与 himl 下标严格平行。
// picture 这一列不是可选项: VB6 的 StdPicture 由 ListImage 持有, 提前 Release 会让
// 句柄语义变得不可预期。

typedef struct {
    wchar_t* key;   // 未命名则 NULL
    void*    pic;   // AddRef 过的 IPicture*; 与 key 同生命周期
    HBITMAP  orig;  // b854: 原图位图副本 (保留原尺寸; 小图进不了 comctl32 时仍能 Draw/Picture)
    int      bw, bh;
} Vb6ImageEntry;

typedef struct {
    const IDispatchVtbl* lpVtbl;  // b854: 本体真 IDispatch（必须是首槽）
    LONG      ref;
    HIMAGELIST himl;         // comctl32 真句柄
    Vb6ImageEntry* ents;
    int       count;
    int       cap;
    int       w, h;          // ImageWidth / ImageHeight
} Vb6ImageList;

static const IDispatchVtbl g_vb6ImageListVtbl;

static void IlPicRelease(void* pic) {
    if (pic) vb6_ReleasePicture(pic);
}

// C29-3: ListImage.Picture 要交给调用方一份**独立引用** (见 vb6_ImageList_PictureAt)。
static void IlPicAddRef(void* pic) {
    if (pic) ((IUnknown*)pic)->lpVtbl->AddRef((IUnknown*)pic);
}

static void IlEntClear(Vb6ImageEntry* e) {
    if (!e) return;
    free(e->key); e->key = NULL;
    IlPicRelease(e->pic); e->pic = NULL;
    if (e->orig) { DeleteObject(e->orig); e->orig = NULL; }
    e->bw = e->bh = 0;
}

static void IlEntsFree(Vb6ImageList* il) {
    if (!il) return;
    for (int i = 0; i < il->count; i++) IlEntClear(&il->ents[i]);
    free(il->ents);
    il->ents = NULL; il->count = 0; il->cap = 0;
}

// 保证容量足够容纳 need 项; 失败返回 -1。
static int IlReserve(Vb6ImageList* il, int need) {
    if (need <= il->cap) return 0;
    int ncap = il->cap ? il->cap : 8;
    while (ncap < need) ncap *= 2;
    Vb6ImageEntry* ne = (Vb6ImageEntry*)realloc(il->ents, (size_t)ncap * sizeof(Vb6ImageEntry));
    if (!ne) return -1;
    for (int i = il->cap; i < ncap; i++) { ne[i].key = NULL; ne[i].pic = NULL; ne[i].orig = NULL; ne[i].bw = ne[i].bh = 0; }
    il->ents = ne; il->cap = ncap;
    return 0;
}

static int IlPushTail(Vb6ImageList* il) {
    if (IlReserve(il, il->count + 1) != 0) return -1;
    il->ents[il->count].key = NULL;
    il->ents[il->count].pic = NULL;
    il->ents[il->count].orig = NULL;
    il->ents[il->count].bw = il->ents[il->count].bh = 0;
    il->count++;
    return 0;
}

// 在 pos 处插入 (后面的整体后移), `Add index, key` 的语义。
// pic 是**已 AddRef** 的对象, 所有权直接转进来。
static int IlInsertAt(Vb6ImageList* il, int pos, const wchar_t* key, void* pic,
                      HBITMAP orig, int bw, int bh) {
    if (pos < 0 || pos > il->count) return -1;
    if (IlReserve(il, il->count + 1) != 0) return -1;
    for (int i = il->count; i > pos; i--) il->ents[i] = il->ents[i - 1];
    il->ents[pos].key = key && key[0] ? _wcsdup(key) : NULL;
    il->ents[pos].pic = pic;
    il->ents[pos].orig = orig;
    il->ents[pos].bw = bw;
    il->ents[pos].bh = bh;
    il->count++;
    return pos;
}

static void IlRemoveAt(Vb6ImageList* il, int idx) {
    if (idx < 0 || idx >= il->count) return;
    if (idx + 1 < il->count) {
        memmove(&il->ents[idx], &il->ents[idx + 1],
                (size_t)(il->count - idx - 1) * sizeof(Vb6ImageEntry));
        // 尾巴上这份已经被搬到 ents[idx] 了, 只留个空壳 —— **绝对不能再 IlEntClear 一遍**。
        // 那些 key/pic 指针的所有权已经归搬到的位置, 再 free/Release 一次就是
        // 双重释放: key 是堆字符串会毁堆, picture 是 AddRef 过的 IPicture 会被提前销毁。
        memset(&il->ents[il->count - 1], 0, sizeof(Vb6ImageEntry));
    } else {
        IlEntClear(&il->ents[idx]);   // 删的正是最后一项, 直接清空即可
    }
    il->count--;
}

static int IlFindKey(Vb6ImageList* il, const wchar_t* key) {
    if (!key || !key[0]) return -1;
    for (int i = 0; i < il->count; i++) {
        if (il->ents[i].key && _wcsicmp(il->ents[i].key, key) == 0) return i;
    }
    return -1;
}

// ===================== 图片字节 → HBITMAP =====================
// 三种输入都能吃:
//   ① 'BM' + BITMAPFILEHEADER(14B) + DIB        —— LoadPicture("x.bmp") 给的就是这种
//   ② 裸 DIB (直接 BITMAPINFOHEADER 起头)        —— **.frx 存的图片就是这个形态**
//   ③ 其它 (JPEG/GIF/PNG/ICO/EMF/WMF)            —— 只能走 OLE IPicture 兜底
// 注意不能用 LoadImageW —— 它对内存缓冲无效 (只吃文件/资源句柄)。
static DWORD IlDibBitsOffset(const BITMAPINFOHEADER* bh) {
    DWORD c = bh->biClrUsed ? bh->biClrUsed : (DWORD)(1u << bh->biBitCount);
    if (bh->biBitCount > 8) c = 0;                       // 无调色板
    if (bh->biCompression == BI_BITFIELDS) c += 3;        // 3 个 RGBTRIPLE (12B)
    return (DWORD)bh->biSize + c * 4;
}

extern int32_t vb6_QueryPictureKind(void* hPicture);

// b933: 旧版 VB6 ImageList .frx 图片 = 22B 包装头 + 24bpp 颜色 DIB + 1bpp AND mask。
// Homefinancing frm_main.frx 的 ImageList1 13 张图标全是这个形态：
//   +6/+7  宽/高字节
//   +14    DIB 块大小 (biSize + 颜色行 + mask 行)
//   +18    DIB 偏移 (22)
// DIB 头里 biHeight 写的是 2*h、biSizeImage = 颜色+mask 紧凑字节数，并不是标准
// 32*h 的 24bpp 扫描线。直接喂 CreateDIBitmap/OleLoadPicture 都会读错甚至崩。
// 这里按宽高重建一张 32bpp top-down DIB，mask=1 的像素 alpha=0，供 ILC_COLOR32 用。
static HBITMAP IlBitmapFromFrxsWrapper(const unsigned char* d, int size) {
    if (size < 22 + 40) return NULL;
    int w = d[6], h = d[7];
    if (w <= 0 || h <= 0) return NULL;
    DWORD dibOff = *(const DWORD*)(const void*)(d + 18);
    DWORD dibSize = *(const DWORD*)(const void*)(d + 14);
    if (dibOff < 22 || dibOff > (DWORD)size || (DWORD)size - dibOff < 40) return NULL;
    const BITMAPINFOHEADER* bh = (const BITMAPINFOHEADER*)(const void*)(d + dibOff);
    if (bh->biSize < 40 || bh->biWidth != w || bh->biHeight != h * 2) return NULL;
    if (bh->biCompression != BI_RGB) return NULL;
    int bpp = bh->biBitCount;
    if (bpp != 1 && bpp != 4 && bpp != 8 && bpp != 24 && bpp != 32) return NULL;
    DWORD palCount = 0;
    if (bpp <= 8) palCount = bh->biClrUsed ? bh->biClrUsed : (1u << bpp);
    if (palCount > 256) return NULL;
    DWORD palBytes = palCount * 4;
    DWORD colorStride = (((DWORD)w * (DWORD)bpp + 31) / 32) * 4;
    DWORD maskStride = (((DWORD)w + 31) / 32) * 4;
    DWORD payload = (DWORD)h * colorStride + (DWORD)h * maskStride;
    if (bh->biSizeImage != 0 && bh->biSizeImage != payload) return NULL;
    if (dibSize != bh->biSize + palBytes + payload) return NULL;
    if (dibOff + dibSize > (DWORD)size) return NULL;

    const unsigned char* pal = (const unsigned char*)bh + bh->biSize;
    const unsigned char* color = pal + palBytes;
    const unsigned char* mask = color + (DWORD)h * colorStride;

    BITMAPINFO bmi;
    ZeroMemory(&bmi, sizeof(bmi));
    bmi.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
    bmi.bmiHeader.biWidth = w;
    bmi.bmiHeader.biHeight = -h;       // top-down DIB section
    bmi.bmiHeader.biPlanes = 1;
    bmi.bmiHeader.biBitCount = 32;
    bmi.bmiHeader.biCompression = BI_RGB;

    void* bits = NULL;
    HDC hdc = GetDC(NULL);
    HBITMAP hbmp = CreateDIBSection(hdc, &bmi, DIB_RGB_COLORS, &bits, NULL, 0);
    ReleaseDC(NULL, hdc);
    if (!hbmp || !bits) { if (hbmp) DeleteObject(hbmp); return NULL; }

    unsigned char* dstBits = (unsigned char*)bits;
    for (int y = 0; y < h; y++) {
        int srcRow = h - 1 - y;        // 源颜色/mask 也是 bottom-up
        const unsigned char* srow = color + (size_t)srcRow * colorStride;
        const unsigned char* mrow = mask + (size_t)srcRow * maskStride;
        unsigned char* drow = dstBits + (size_t)y * (size_t)w * 4;
        for (int x = 0; x < w; x++) {
            unsigned char b = 0, g = 0, r = 0;
            if (bpp == 24) {
                b = srow[x * 3 + 0]; g = srow[x * 3 + 1]; r = srow[x * 3 + 2];
            } else if (bpp == 32) {
                b = srow[x * 4 + 0]; g = srow[x * 4 + 1]; r = srow[x * 4 + 2];
            } else {
                unsigned idx = 0;
                if (bpp == 8) idx = srow[x];
                else if (bpp == 4) idx = (srow[x >> 1] >> ((x & 1) ? 0 : 4)) & 0x0F;
                else idx = (srow[x >> 3] & (0x80 >> (x & 7))) ? 1u : 0u;
                if (idx < palCount) {
                    b = pal[idx * 4 + 0]; g = pal[idx * 4 + 1]; r = pal[idx * 4 + 2];
                }
            }
            int transparent = (mrow[x >> 3] & (0x80 >> (x & 7))) ? 1 : 0;
            drow[x * 4 + 0] = b;
            drow[x * 4 + 1] = g;
            drow[x * 4 + 2] = r;
            drow[x * 4 + 3] = transparent ? 0 : 255;
        }
    }
    return hbmp;
}

static HBITMAP IlIconToBitmap(HICON hicon) {
    if (!hicon) return NULL;
    ICONINFO ii;
    if (!GetIconInfo(hicon, &ii)) return NULL;
    BITMAP bm;
    if (!ii.hbmColor || !GetObjectW(ii.hbmColor, sizeof(bm), &bm)) {
        if (ii.hbmColor) DeleteObject(ii.hbmColor);
        if (ii.hbmMask) DeleteObject(ii.hbmMask);
        return NULL;
    }
    int w = bm.bmWidth, h = bm.bmHeight;
    HDC scr = GetDC(NULL);
    HDC dc = CreateCompatibleDC(scr);
    HBITMAP out = CreateCompatibleBitmap(scr, w, h);
    if (dc && out) {
        HGDIOBJ old = SelectObject(dc, out);
        DrawIconEx(dc, 0, 0, hicon, 0, 0, 0, NULL, DI_NORMAL);
        SelectObject(dc, old);
    } else if (out) { DeleteObject(out); out = NULL; }
    if (dc) DeleteDC(dc);
    ReleaseDC(NULL, scr);
    DeleteObject(ii.hbmColor);
    DeleteObject(ii.hbmMask);
    return out;
}

// 粗判"这串字节像不像一个尺寸自洽的裸 DIB": 头是 40 字节版, 宽高和体积能对得上。
static int IlLooksLikeDib(const unsigned char* d, int size) {
    if (size < 40) return 0;
    const BITMAPINFOHEADER* bh = (const BITMAPINFOHEADER*)(const void*)d;
    if (bh->biSize != 40) return 0;
    LONG h = bh->biHeight < 0 ? -bh->biHeight : bh->biHeight;   // top-down 是负高度
    if (bh->biWidth <= 0 || bh->biWidth > 8192 || h <= 0 || h > 8192) return 0;
    DWORD px = (DWORD)h * (DWORD)bh->biWidth * ((DWORD)bh->biBitCount + 7) / 8;
    DWORD bmp = bh->biSizeImage ? bh->biSizeImage : px;
    LONG need = (LONG)bh->biSize + (LONG)IlDibBitsOffset(bh) - 40 + (LONG)bmp;
    return size >= need && size <= need + 4096;   // 尾部允许少量填充
}

static HBITMAP IlBitmapFromMem(const void* data, int size) {
    if (!data || size <= 0) return NULL;
    const unsigned char* d = (const unsigned char*)data;
    const BITMAPINFOHEADER* bh = NULL;
    const void* bits = NULL;

    if (size >= 54 && d[0] == 'B' && d[1] == 'M') {              // ① 带 14B 文件头
        bh = (const BITMAPINFOHEADER*)(const void*)(d + 14);
        /* b865: 像素起点必须取 bfOffBits, 不能写死 14+biSize。8bpp 图标/按钮图
         * (KafraDesk frmPopup.frx ImageList2 的 26x20 图, clrUsed=55、bfOffBits=274)
         * 在信息头之后还有调色板; 此前把调色板字节当像素喂给 CreateDIBitmap,
         * 三个图标变成黑块、hover 图整块全黑。 */
        if (bh->biSize >= 40) {
            DWORD off = *(const DWORD*)(const void*)(d + 10);
            if (off >= 14 + (DWORD)bh->biSize && off < (DWORD)size) bits = d + off;
        }
    } else if (IlLooksLikeDib(d, size)) {                        // ② 裸 DIB (.frx)
        bh = (const BITMAPINFOHEADER*)(const void*)d;
        bits = d + IlDibBitsOffset(bh);
    }

    if (bh && bits) {
        HDC hdc = GetDC(NULL);
        HBITMAP hbmp = CreateDIBitmap(hdc, bh, CBM_INIT, bits, bh, DIB_RGB_COLORS);
        ReleaseDC(NULL, hdc);
        if (hbmp) return hbmp;
    }

    /* b933: 旧版 ImageList .frx 图片 = 22B 包装头 + 24bpp 颜色 + 1bpp mask */
    {
        HBITMAP hbmp = IlBitmapFromFrxsWrapper(d, size);
        if (hbmp) return hbmp;
    }

    // ③ 兜底: JPEG/GIF/PNG/ICO/EMF/WMF。注意 vb6_LoadPictureFromMemory 的
    // 返回值是 **裸 GDI 句柄**（BMP=HBITMAP / ICO=HICON / 元文件=HENHMETAFILE），
    // 不是 IPicture* —— 旧代码拿它当 COM 对象读 lpVtbl 会直接 0xc0000005。
    void* loaded = vb6_LoadPictureFromMemory(data, size);
    if (!loaded) return NULL;
    int32_t kind = vb6_QueryPictureKind(loaded);
    if (kind == 1) return (HBITMAP)loaded;                    /* VB6_PICTYPE_BITMAP */
    if (kind == 2) {                                          /* VB6_PICTYPE_ICON */
        HBITMAP hbmp = IlIconToBitmap((HICON)loaded);
        DestroyIcon((HICON)loaded);
        return hbmp;
    }
    if (kind == 3) DeleteEnhMetaFile((HENHMETAFILE)loaded);   /* ENHMETAFILE */
    return NULL;
}

// ===================== IDispatch 包装 (b854) =====================
// 之前 vb6_com_<ImageList> 是裸 Vb6ImageList*（首槽 HIMAGELIST），既不是 IDispatch，
// 又被 RagButtonResource.ImageResource 以 Object 返回、SuperRagButton.myImageList 晚绑定
// 调 ListImages(...).Draw ⇒ C3_LATEBIND_MISS 708 条。这里把本体做成真 IDispatch：
//   ListImages     属性读：无参 → 集合对象 (vb6_ImageList_ListImages)；
//                  带 1 参 → 直接交回 ListImage 对象（兼容现有生成码的合并调用形态）
//   ImageWidth/Height 只读（带参写不在本类型上走）
static ULONG STDMETHODCALLTYPE il_AddRef(IUnknown* This) {
    Vb6ImageList* il = (Vb6ImageList*)This;
    return (ULONG)InterlockedIncrement(&il->ref);
}

static void IlDispose(Vb6ImageList* il) {
    if (!il) return;
    if (il->himl) { ImageList_Destroy(il->himl); il->himl = NULL; }
    IlEntsFree(il);
    free(il);
}

static ULONG STDMETHODCALLTYPE il_Release(IUnknown* This) {
    Vb6ImageList* il = (Vb6ImageList*)This;
    if (!il) return 0;
    LONG r = InterlockedDecrement(&il->ref);
    if (r <= 0) { IlDispose(il); return 0; }
    return (ULONG)r;
}

static HRESULT STDMETHODCALLTYPE il_QueryInterface(IUnknown* This, REFIID riid, void** ppv) {
    if (!ppv) return E_POINTER;
    if (IsEqualIID(riid, &IID_IUnknown) || IsEqualIID(riid, &IID_IDispatch)) {
        *ppv = (void*)This;
        il_AddRef(This);
        return S_OK;
    }
    *ppv = NULL;
    return E_NOINTERFACE;
}

static HRESULT STDMETHODCALLTYPE il_GetTypeInfoCount(IDispatch* This, UINT* pctinfo) {
    (void)This;
    if (pctinfo) *pctinfo = 0;
    return S_OK;
}

static HRESULT STDMETHODCALLTYPE il_GetTypeInfo(IDispatch* This, UINT iTInfo, LCID lcid, ITypeInfo** ppTInfo) {
    (void)This; (void)iTInfo; (void)lcid;
    if (ppTInfo) *ppTInfo = NULL;
    return E_NOTIMPL;
}

static HRESULT STDMETHODCALLTYPE il_GetIDsOfNames(IDispatch* This, REFIID riid, LPOLESTR* rgszNames,
                                                  UINT cNames, LCID lcid, DISPID* rgDispId) {
    (void)This; (void)riid; (void)lcid;
    if (!rgszNames || cNames < 1 || !rgszNames[0] || !rgDispId) return DISP_E_UNKNOWNNAME;
    if (_wcsicmp(rgszNames[0], L"ListImages") == 0) { rgDispId[0] = 1; return S_OK; }
    if (_wcsicmp(rgszNames[0], L"ImageWidth") == 0) { rgDispId[0] = 2; return S_OK; }
    if (_wcsicmp(rgszNames[0], L"ImageHeight") == 0) { rgDispId[0] = 3; return S_OK; }
    return DISP_E_UNKNOWNNAME;
}

static HRESULT STDMETHODCALLTYPE il_Invoke(IDispatch* This, DISPID dispid, REFIID riid, LCID lcid,
                                          WORD flags, DISPPARAMS* dp, VARIANT* result,
                                          EXCEPINFO* ei, UINT* ae) {
    (void)riid; (void)lcid; (void)flags; (void)ei; (void)ae;
    Vb6ImageList* il = (Vb6ImageList*)This;
    if (result) VariantInit(result);
    if (!il) return E_POINTER;
    if (dispid == 1) {
        void* obj = NULL;
        VARIANT* a0 = (dp && dp->cArgs > 0 && dp->rgvarg) ? &dp->rgvarg[dp->cArgs - 1] : NULL;
        int hasArg = (a0 && a0->vt != VT_EMPTY && a0->vt != VT_ERROR);
        if (hasArg) {
            obj = vb6_MemberObj_ImageList_Item((void*)il, (void*)a0);
        } else {
            obj = vb6_ImageList_ListImages((void*)il);
        }
        if (result) {
            if (obj) { result->vt = VT_DISPATCH; result->pdispVal = (IDispatch*)obj; }
            else result->vt = VT_EMPTY;
        }
        return S_OK;
    }
    if (dispid == 2) {
        if (result) { result->vt = VT_I4; result->lVal = il->w; }
        return S_OK;
    }
    if (dispid == 3) {
        if (result) { result->vt = VT_I4; result->lVal = il->h; }
        return S_OK;
    }
    return DISP_E_MEMBERNOTFOUND;
}

static const IDispatchVtbl g_vb6ImageListVtbl = {
    (HRESULT (STDMETHODCALLTYPE*)(IUnknown*, REFIID, void**))il_QueryInterface,
    il_AddRef,
    il_Release,
    (HRESULT (STDMETHODCALLTYPE*)(IDispatch*, UINT*))il_GetTypeInfoCount,
    (HRESULT (STDMETHODCALLTYPE*)(IDispatch*, UINT, LCID, ITypeInfo**))il_GetTypeInfo,
    (HRESULT (STDMETHODCALLTYPE*)(IDispatch*, REFIID, LPOLESTR*, UINT, LCID, DISPID*))il_GetIDsOfNames,
    (HRESULT (STDMETHODCALLTYPE*)(IDispatch*, DISPID, REFIID, LCID, WORD, DISPPARAMS*, VARIANT*, EXCEPINFO*, UINT*))il_Invoke
};

// ===================== 对外 API =====================

// 创建: 先按 ImageWidth/ImageHeight 建空表, 之后由第一张图定最终尺寸 (与 VB6 一致)。
// slot 是生成代码里 `static void* vb6_com_<Name>` 的**地址**, 这里把实例写进去。
void vb6_ImageList_Create(void** slot, int32_t width, int32_t height) {
    if (!slot) return;
    Vb6ImageList* il = (Vb6ImageList*)calloc(1, sizeof(Vb6ImageList));
    if (!il) return;
    il->lpVtbl = &g_vb6ImageListVtbl;
    il->ref = 1;

    il->w = width  > 0 ? width  : 16;    // VB6 ImageList 默认 16x16
    il->h = height > 0 ? height : 16;

    il->himl = ImageList_Create(il->w, il->h, ILC_COLOR32 | ILC_MASK, 1, 8);
    if (!il->himl) { free(il); return; }

    *slot = il;
}

void vb6_ImageList_Destroy(void* slot) {
    if (!slot) return;
    il_Release((IUnknown*)slot);
}

int32_t vb6_GetImageListImageWidth(void* slot) {
    Vb6ImageList* il = (Vb6ImageList*)slot;
    return il ? (int32_t)il->w : 0;
}
void vb6_SetImageListImageWidth(void* slot, int32_t val) {
    Vb6ImageList* il = (Vb6ImageList*)slot;
    if (!il || val <= 0) return;   // VB6: 已加图后改尺寸会报错, 这里静默忽略
    il->w = val;
}
int32_t vb6_GetImageListImageHeight(void* slot) {
    Vb6ImageList* il = (Vb6ImageList*)slot;
    return il ? (int32_t)il->h : 0;
}
void vb6_SetImageListImageHeight(void* slot, int32_t val) {
    Vb6ImageList* il = (Vb6ImageList*)slot;
    if (!il || val <= 0) return;
    il->h = val;
}

// 把一张已经是 HBITMAP/HICON 的图塞进去并同步 key 表, 返回 VB6 的 1 基 Index (失败 0)。
// pos<0 = 追加; pos>=0 = 插到该位置并把后面的往后推 (VB6 `Add index, key, picture`)。
// keepPic 是**已 AddRef** 的 IPicture (可为 NULL = 设计期字节烤出来的位图), 会挂在本条上。
static int32_t IlAddHandle(Vb6ImageList* il, int pos, const wchar_t* key, HANDLE hpic,
                           int isIcon, void* keepPic, HBITMAP orig, int bw, int bh) {
    if (!il || !il->himl || !hpic) return 0;

    // VB6: index 越界 (大于当前数量) 退化为追加 —— 与 comctl32 的钳位行为一致。
    int have = ImageList_GetImageCount(il->himl);
    if (pos > have) pos = have;

    int idx = isIcon ? ImageList_AddIcon(il->himl, (HICON)hpic)
                     : ImageList_Add(il->himl, (HBITMAP)hpic, NULL);
    if (idx < 0) {
        // b854: MSComctlLib 允许 ListImage 原图比 ImageWidth/Height 小 (KafraDesk
        // RagButtonResource.ImageList1: 8x20 的表里塞 2x20 的 mid/midup 皮肤条,
        // 1 像素一铺)。comctl32 ImageList_Add 对宽度不足 cx 的位图直接失败, 这里
        // 塞一张 cx×cy 透明占位图保持下标与 ents 严格平行, 真图放 entry.orig 供
        // ListImage.Draw / .Picture 用。
        HDC sdc = GetDC(NULL);
        HBITMAP blank = CreateCompatibleBitmap(sdc, il->w, il->h);
        ReleaseDC(NULL, sdc);
        if (blank) {
            idx = ImageList_Add(il->himl, blank, NULL);
            DeleteObject(blank);
        }
        if (idx < 0) return 0;
    }

    // key/pic 表的维护: 插到中间就插入+后移; 追加就挂尾; 落到已有下标上则原地替换。
    if (pos >= 0 && pos < have) {
        if (IlInsertAt(il, pos, key, keepPic, orig, bw, bh) < 0) return 0;
    } else if (idx >= il->count) {
        if (IlPushTail(il) < 0) return 0;
        il->ents[il->count - 1].key = key && key[0] ? _wcsdup(key) : NULL;
        il->ents[il->count - 1].pic = keepPic;
        il->ents[il->count - 1].orig = orig;
        il->ents[il->count - 1].bw = bw;
        il->ents[il->count - 1].bh = bh;
    } else {
        IlEntClear(&il->ents[idx]);   // 原地替换: 旧 key/picture 一起放掉
        il->ents[idx].key = key && key[0] ? _wcsdup(key) : NULL;
        il->ents[idx].pic = keepPic;
        il->ents[idx].orig = orig;
        il->ents[idx].bw = bw;
        il->ents[idx].bh = bh;
    }
    return idx + 1;   // VB6 Index 1 基
}

// ListImages.Add([index], [key], [picture]) —— picture 就是 **LoadPicture() 的返回值**
// (VB6 的 StdPicture = 活着的 IPicture)。要注意不能直接拿 get_Handle 得到的句柄当
// "用完即弃的 HBITMAP": VB6 语义下 ListImage 持有这份 picture, 这里照做 ——
// AddRef 一份存在 ents[i].pic 里, 等 Remove/Clear/Destroy 时再 Release。
int32_t vb6_ImageList_AddPicture(void* slot, int32_t index, const wchar_t* key,
                                 void* picture) {
    Vb6ImageList* il = (Vb6ImageList*)slot;
    if (!il || !picture) return 0;

    // 类型判别走 IPicture::Type (PICTTYPE: 1=BITMAP 2=METAFILE 3=ICON),
    // 比 GetObjectType 问 GDI 可靠 —— 图标文件和图标化的位图都能分清。
    int32_t kind = 1;
    void* hpic = vb6_PictureHandleOf(picture, &kind);
    if (!hpic) return 0;

    IPicture* p = (IPicture*)picture;
    p->lpVtbl->AddRef(p);
    int pos = (index > 0) ? (int)index - 1 : -1;
    HBITMAP orig = NULL;
    int bw = 0, bh = 0;
    if (kind == 1) {
        orig = (HBITMAP)CopyImage((HANDLE)hpic, IMAGE_BITMAP, 0, 0, 0);
        if (orig) {
            BITMAP bm;
            if (GetObject(orig, sizeof(bm), &bm)) { bw = bm.bmWidth; bh = bm.bmHeight; }
        }
    }
    int32_t r = IlAddHandle(il, pos, key, hpic, kind == 3, p, orig, bw, bh);
    if (r == 0) {
        if (orig) DeleteObject(orig);
        vb6_ReleasePicture(p);   // Add 失败, 把刚加的引用还回去, 别泄漏
    }
    return r;
}

// 设计期: cgen 已把 .frx 里的图片烤成 hex 字节数组, 直接灌进去。
int32_t vb6_ImageList_AddDesignTimeImage(void* slot, const wchar_t* key,
                                         const void* data, int32_t size) {
    Vb6ImageList* il = (Vb6ImageList*)slot;
    if (!il || !il->himl || !data || size <= 0) return 0;
    HBITMAP hbmp = IlBitmapFromMem(data, (int)size);
    if (!hbmp) return 0;
    HBITMAP orig = (HBITMAP)CopyImage(hbmp, IMAGE_BITMAP, 0, 0, 0);
    int bw = 0, bh = 0;
    if (orig) {
        BITMAP bm;
        if (GetObject(orig, sizeof(bm), &bm)) { bw = bm.bmWidth; bh = bm.bmHeight; }
    }
    int32_t r = IlAddHandle(il, -1, key, hbmp, 0, NULL, orig, bw, bh);
    if (r == 0 && orig) DeleteObject(orig);
    DeleteObject(hbmp);   // 临时位图已经拷进 himl, 加完就可以销毁
    return r;
}

// ListImages.Remove 的数字形态 (VB6 也吃 `Remove 1`)
void vb6_ImageList_RemoveAtIndex(void* slot, int32_t index) {
    vb6_ImageList_RemoveImage(slot, NULL, index);
}

// ListImages.Remove(index 或 key) —— VB6 两种都接受。
void vb6_ImageList_RemoveImage(void* slot, const wchar_t* keyOrIndex, int32_t index) {
    Vb6ImageList* il = (Vb6ImageList*)slot;
    if (!il || !il->himl) return;

    int idx = -1;
    if (keyOrIndex && keyOrIndex[0]) {
        idx = IlFindKey(il, keyOrIndex);
        if (idx < 0) idx = _wtoi(keyOrIndex);   // 纯数字字符串按下标
    }
    if (idx < 0 && index > 0) idx = (int)index - 1;
    if (idx < 0) return;

    ImageList_Remove(il->himl, idx);
    IlRemoveAt(il, idx);
}

void vb6_ImageList_ClearImages(void* slot) {
    Vb6ImageList* il = (Vb6ImageList*)slot;
    if (!il || !il->himl) return;
    ImageList_RemoveAll(il->himl);
    IlEntsFree(il);
}

int32_t vb6_GetImageListCount(void* slot) {
    Vb6ImageList* il = (Vb6ImageList*)slot;
    return (il && il->himl) ? (int32_t)ImageList_GetImageCount(il->himl) : 0;
}

// ListImage.Index (1 基; 越界返回 0)
// 注意**:生成代码传进来的就是 VB6 的 1 基 Index** (`ListImages(2).Index` 发
// `vb6_ImageListIndexAt(slot, 2)`), 所以这里第一步减一, 出口原样返回 1 基。
int32_t vb6_ImageListIndexAt(void* slot, int32_t index) {
    Vb6ImageList* il = (Vb6ImageList*)slot;
    int i = (int)index - 1;
    if (!il || i < 0 || i >= il->count) return 0;
    return index;
}

// ListImage.Key (传 1 基 Index)
void* vb6_GetImageListKeyAt(void* slot, int32_t index) {
    Vb6ImageList* il = (Vb6ImageList*)slot;
    int i = (int)index - 1;
    if (!il || i < 0 || i >= il->count || !il->ents[i].key) return NULL;
    return (void*)vb6_BSTR_FromStr(il->ents[i].key);
}

// ListImage.Picture (传 1 基 Index) —— 返回活着的 IPicture* (VB6 的 StdPicture)。
// 槽里那份是**宿主长期持有**的引用, 这里再 AddRef 一份给调用方: 否则宿主 Remove 掉
// 这张图的那一刻, 调用方手里的指针就悬垂了 (C29-3 的成员对象会把它包进 VARIANT)。
void* vb6_ImageList_PictureAt(void* slot, int32_t index) {
    Vb6ImageList* il = (Vb6ImageList*)slot;
    int i = (int)index - 1;
    if (!il || i < 0 || i >= il->count) return NULL;
    Vb6ImageEntry* e = &il->ents[i];
    if (e->pic) { IlPicAddRef(e->pic); return e->pic; }
    // b854: 设计期 .frx/.ctx 烤进来的图之前只进 himl、entry.pic 为 NULL,
    // frmPopup 里 `ImageList1.ListImages("closeoff").Picture` 会拿到 Nothing,
    // 按钮运行时换肤全部失效。这里用原图副本现造一枚 IPicture（自己持有一份
    // 位图副本, fOwn=TRUE）交回。
    if (e->orig) {
        HBITMAP copy = (HBITMAP)CopyImage(e->orig, IMAGE_BITMAP, 0, 0, 0);
        if (!copy) return NULL;
        PICTDESC pd;
        memset(&pd, 0, sizeof(pd));
        pd.cbSizeofstruct = sizeof(pd);
        pd.picType = PICTYPE_BITMAP;
        pd.bmp.hbitmap = copy;
        void* pic = NULL;
        if (SUCCEEDED(OleCreatePictureIndirect(&pd, &IID_IPicture, TRUE, &pic)) && pic) return pic;
        DeleteObject(copy);
    }
    return NULL;
}

// b854: ListImage.Draw hDC, x, y[, Style] —— 把指定图直接画到目标 HDC。
// KafraDesk SuperRagButton.DrawBG 用 `myImageList.ListImages("mid").Draw picButtonMain.hdc, x, 0`
// 拼三段皮肤; mid/midup 原始尺寸 2x20 < ImageWidth 8, 进 comctl32 表是占位图,
// 这里按 entry.orig 的**原尺寸** BitBlt（VB6 的 ListImage.Draw 就是画原图）。
void vb6_ImageList_DrawAt(void* slot, int32_t index, void* hdc, int32_t x, int32_t y,
                          int32_t style) {
    (void)style;
    Vb6ImageList* il = (Vb6ImageList*)slot;
    int i = (int)index - 1;
    if (!il || !il->himl || !hdc || i < 0 || i >= il->count) return;
    /* VB6 ListImage.Draw 的 x/y 是**缇** (ListView/PictureBox 同族): RagButton2.ctl
     * 用 `(8+i)*15` 拼三段皮肤, 15 缇 = 96dpi 下 1 像素。此前原样当像素传给 BitBlt,
     * 于是 mid 从 x=120 才起笔, 一颗 53px 宽的按钮只能看到 left 那 8px。按目标 DC
     * 的 DPI 折成像素, 无清单工程 96dpi 下逐像素等价, 120dpi 下按屏幕比例落位。 */
    {
        int dpiX = GetDeviceCaps((HDC)hdc, LOGPIXELSX);
        int dpiY = GetDeviceCaps((HDC)hdc, LOGPIXELSY);
        if (dpiX <= 0) dpiX = 96;
        if (dpiY <= 0) dpiY = 96;
        x = MulDiv(x, dpiX, 1440);
        y = MulDiv(y, dpiY, 1440);
    }
    Vb6ImageEntry* e = &il->ents[i];
    if (e->orig && e->bw > 0 && e->bh > 0) {
        HDC mdc = CreateCompatibleDC((HDC)hdc);
        if (mdc) {
            HGDIOBJ old = SelectObject(mdc, e->orig);
            BitBlt((HDC)hdc, x, y, e->bw, e->bh, mdc, 0, 0, SRCCOPY);
            SelectObject(mdc, old);
            DeleteDC(mdc);
            return;
        }
    }
    ImageList_Draw(il->himl, i, (HDC)hdc, x, y, ILD_NORMAL);
}

// ListImages("KeyString") —— VB6 允许**按 Key 取项**, 生成的表达式里 Item 的实参是个
// 宽字符串字面量而不是下标。这里按下标查不着就退化成按 Key 查 (VB6 也是这个优先级)。
void* vb6_GetImageListKeyByKey(void* slot, const wchar_t* key) {
    Vb6ImageList* il = (Vb6ImageList*)slot;
    if (!il || !key || !key[0]) return NULL;
    int i = IlFindKey(il, key);
    if (i < 0) return NULL;
    return (void*)vb6_BSTR_FromStr(il->ents[i].key);
}

// ListImages("KeyString").Index —— 同上, 按 Key 找到后返回 1 基 Index
int32_t vb6_ImageListIndexByKey(void* slot, const wchar_t* key) {
    Vb6ImageList* il = (Vb6ImageList*)slot;
    if (!il || !key || !key[0]) return 0;
    int i = IlFindKey(il, key);
    return i < 0 ? 0 : i + 1;
}

// 给后续控件 (Toolbar/TreeView/ListView) 拿真 HIMAGELIST。
void* vb6_GetImageListHandle(void* slot) {
    Vb6ImageList* il = (Vb6ImageList*)slot;
    return il ? (void*)il->himl : NULL;
}

#endif  /* _WIN32 */
