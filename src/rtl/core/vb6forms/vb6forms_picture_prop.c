// vb6forms_picture_prop.c - vb6forms 模块拆分: Picture 属性读写 + Image Stretch + WM_PAINT 子类化
// 由 vb6forms_picture.c 拆出 (2026-09-17, 纯搬移, 零行为改动)
// 本文件内的 static vb6_ImageSubclassProc 只被 vb6_InstallImageSubclass 使用, 同文件内可见.

#ifdef _WIN32
#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <windows.h>
#include <shellapi.h>
#include <commctrl.h>
#endif

#include "vb6forms.h"
#include "vb6forms_internal.h"
#include "vb6forms_uc_internal.h"
#include <stdio.h>
#include <stdarg.h>

#include <stdlib.h>   /* malloc, free */
#include <oleauto.h>  /* SysAllocString, BSTR */
#include <olectl.h>   /* IPicture, OleLoadPicture, OLE_HANDLE */
#include <math.h>     /* b999: floor() for separable tap weights */
#ifdef _MSC_VER
#include <emmintrin.h>  /* b999: SSE2 separable resampler */
#endif
#include "vb6rtl_variant.h"   /* 账 <438>: vb6_VARIANT (窗体 PaintPicture 形参) */

/* Fix P-BMP-3D: vb6rtl_com.c 提供的 Picture 注册表。不直接 include
 * vb6rtl_class_com.h (本 TU 无 vb6rtl_variant.h 依赖链), 签名只涉及
 * void* 与 const, 本地 extern 声明即可完成前向声明。 */
extern void vb6_PictureRegister(void* picture);
extern int  vb6_PictureIsRegistered(const void* picture);
extern void vb6_AutoRedrawRefit(void* hwnd);   /* vb6forms_widget_prop.c (Fix c3-menu3d) */


static void vb6_ImagePaintHelper(HWND hwnd, HDC hdc);

/* 刀B #111: 窗体 WM_ERASEBKGND 通用擦背景 —— VB6 语义 = BackColor 先铺满客户区,
 * Form.Picture 锚定 0,0 按**原尺寸**画在其上(不拉伸, 控件之下)。
 * VB6_Picture prop 装的可能是两种东西 (vb6_LoadPictureFromMemory 两条出口):
 *   ① BMP 直读成功的裸 HBITMAP → GetObjectType==OBJ_BITMAP, BitBlt;
 *   ② OleLoadPicture 的 IPicture COM 对象 (JPEG/GIF/EMF 等) → Render 原尺寸。
 * 旧生成码只认 ①, ② GetObjectType 不中 → break → DefWindowProc 平涂
 * (AnimationForm frmTest 实证: 背景图 292KB 非裸 BMP, 整窗变纯色)。 */
int vb6_FormEraseBackground(void* hwnd, void* hdcRaw) {
    HWND hw = (HWND)hwnd;
    HDC hdc = (HDC)hdcRaw;
    if (GetEnvironmentVariableA("C3_FORMS_TRACE", NULL, 0) > 0)
        fprintf(stderr, "[C3_FORMS] FormEraseBg hwnd=%p hdc=%p pic=%p bmp=%d ipic=%d bg=0x%06lX\n",
                (void*)hw, (void*)hdc, (void*)GetPropW(hw, L"VB6_Picture"),
                (int)(GetPropW(hw, L"VB6_Picture") && GetObjectType((HGDIOBJ)GetPropW(hw, L"VB6_Picture")) == OBJ_BITMAP),
                (int)(GetPropW(hw, L"VB6_IPicture") != NULL),
                (unsigned long)vb6_ColorToColorRef(vb6_GetControlBackColor(hwnd)));
    if (!hw || !hdc) return 0;
    RECT rc;
    GetClientRect(hw, &rc);
    {
        HBRUSH br = CreateSolidBrush(vb6_ColorToColorRef(vb6_GetControlBackColor(hwnd)));
        if (br) { FillRect(hdc, &rc, br); DeleteObject(br); }
    }
    HANDLE hPic = GetPropW(hw, L"VB6_Picture");
    if (!hPic) return 1;
    if (GetObjectType((HGDIOBJ)hPic) == OBJ_BITMAP) {
        BITMAP bm;
        if (GetObjectW((HGDIOBJ)hPic, sizeof(bm), &bm)) {
            /* 刀B #112 (AnimationForm frmTest 125% DPI 右侧/下方空白): 裸位图的自然尺寸是
             * 96 DPI 的像素数; VB6 进程 DPI 无感知, OS 把整个窗体(连同背景图)等比放大到
             * 当前 DPI。C3 是 DPI 感知的: 客户区由设计缇按本机 DPI 折成像素(10635 缇 =
             * 886px @120DPI), 背景图若还按 96DPI 原像素 707px 贴, 右侧/下方就露空白。
             * 折法: 96DPI 像素 → 缇(×15) → 本机 DPI 像素(vb6_TwipToX/Y, 唯一换算权威)。 */
            int dstW = vb6_TwipToX(bm.bmWidth * 15);
            int dstH = vb6_TwipToY(bm.bmHeight * 15);
            if (dstW <= 0 || dstH <= 0) { dstW = bm.bmWidth; dstH = bm.bmHeight; }
            HDC mc = CreateCompatibleDC(hdc);
            if (mc) {
                HBITMAP ob = (HBITMAP)SelectObject(mc, (HBITMAP)hPic);
                if (dstW == bm.bmWidth && dstH == bm.bmHeight) {
                    BitBlt(hdc, 0, 0, dstW, dstH, mc, 0, 0, SRCCOPY);
                } else {
                    /* 125% 等比放大; HALFTONE 与 OS 拉伸观感一致 */
                    SetStretchBltMode(hdc, HALFTONE);
                    SetBrushOrgEx(hdc, 0, 0, NULL);
                    StretchBlt(hdc, 0, 0, dstW, dstH, mc, 0, 0, bm.bmWidth, bm.bmHeight, SRCCOPY);
                }
                SelectObject(mc, ob);
                DeleteDC(mc);
            }
        }
        return 1;
    }
    {
        /* IPicture::Render: 目的 0,0 + 原像素尺寸 (himetric→px 按**本窗 DC** 的 DPI,
         * 与 vb6_FPP_naturalSizeOnDc 同口径), 源 = 全图 himetric。 */
        IPicture* pPic = (IPicture*)hPic;
        OLE_XSIZE_HIMETRIC hmW = 0;
        OLE_YSIZE_HIMETRIC hmH = 0;
        if (!pPic || !pPic->lpVtbl || !pPic->lpVtbl->Render) return 1;
        pPic->lpVtbl->get_Width(pPic, &hmW);
        pPic->lpVtbl->get_Height(pPic, &hmH);
        /* himetric→px 走权威 vb6_HimetricToPxX/Y (vb6forms.c:232, zhang298 唯一换算点;
         * 本文件不许再出现本地乘除 — statusbar_panel_hm R2 名单) */
        int pxW = vb6_HimetricToPxX((int)hmW);
        int pxH = vb6_HimetricToPxY((int)hmH);
        pPic->lpVtbl->Render(pPic, hdc, 0, 0, pxW, pxH, 0, 0, hmW, hmH, NULL);
    }
    return 1;
}

/* 账 <transparency>: 这枚窗口是不是**窗体** (生成类名 "VB6_Form_<name>")。
   窗体的 Picture 有自己的上屏路径 —— 生成的 WM_PAINT 把 VB6_AutoRedrawDC 整块
   BitBlt 出来 (vb6_FormPaintBlitAutoRedraw), 而 `Me.Picture = Me.Image` 交进来的
   Picture 包的就是这张 AutoRedraw 位图本身。以前这里一视同仁地装 Image 控件子类:
   ① 子类吞掉 WM_PAINT, 生成的 AutoRedraw 上屏分支永不执行;
   ② 子类按 RGBA 透明口径画位图 —— GDI 造的位图 alpha 字节是 0, 整幅被画成透明;
   ③ 紧接着 vb6_MirrorPictureToAutoRedraw 把这张位图**画回它自己**, 内容被抹掉。
   实测 (ucSegmentedControl 的 uc11 Transparent): 点完 SetPicture done 后再无
   `[FPP] WM_PAINT`, 背景恒白。窗体必须留在生成代码那条绘制链上。 */
static int vb6_IsFormHostWindow(HWND hw) {
    WCHAR cls[64] = {0};
    if (!hw) return 0;
    GetClassNameW(hw, cls, 64);
    return wcsncmp(cls, L"VB6_Form_", 9) == 0;
}

/* Fix P-BMP-3D (AutoRedraw 后备): PictureBox 设 AutoRedraw=True 时, 图片必须
 * 同步渲染进 VB6_AutoRedrawDC 记忆位图 —— 否则 `.hdc` (vb6_ControlDrawDC 交的
 * 就是这张) 恒为空, 后续 `.Picture`/BitBlt(Me.hdc, ..., ctl.hdc, ...) 合成类
 * 程序 (如 3DMenu) 全看不到图。屏幕 WM_PAINT 与记忆 DC 各自画一份。 */
static void vb6_MirrorPictureToAutoRedraw(HWND hw) {
    HDC ar = (HDC)GetPropW(hw, L"VB6_AutoRedrawDC");
    if (ar) vb6_ImagePaintHelper(hw, ar);
}

/* Fix <vbeclipse> 2026-10-07: 窗体 WM_PAINT 的 AutoRedraw 镜像 (见 vb6forms_controls.h 说明)。
 * 只在窗体持有 VB6_AutoRedrawDC 时有动作; 无 ARDC 的窗体 (AutoRedraw=False) 原样直绘。 */
void vb6_FormPaintBlitAutoRedraw(void* hwndForm, void* hdc) {
    if (!hwndForm || !hdc) return;
    HDC ar = (HDC)GetPropW((HWND)hwndForm, L"VB6_AutoRedrawDC");
    if (getenv("C3_FPP_TRACE")) {
        fprintf(stderr, "[FPP] WM_PAINT hwnd=%p ar=%p\n", hwndForm, (void*)ar);
        fflush(stderr);
    }
    if (!ar) return;
    if (getenv("C3_FPP_TRACE")) {
        fprintf(stderr, "[FPP] BlitAR dc=%p hdc=%p px00=%06X pxmid=%06X\n", (void*)ar, hdc,
                (unsigned)(GetPixel(ar, 0, 0) & 0xFFFFFF),
                (unsigned)(GetPixel(ar, 500, 300) & 0xFFFFFF));
        fflush(stderr);
    }
    RECT rc;
    if (!GetClientRect((HWND)hwndForm, &rc)) return;
    BitBlt((HDC)hdc, 0, 0, rc.right, rc.bottom, ar, 0, 0, SRCCOPY);
}

/* Fix <Command2>: 控件 Picture 的 C 面必须是**真 COM IPictureDisp**。
 *
 * VB 语义 `Property Get Picture() As IPictureDisp` 交出去的是**对象**
 * (`Picture.Handle` / `.Type` / `.Width` / `.Height` 全走 IDispatch 派发)，
 * 而 `vb6_SetControlPicture` 的裸 GDI 句柄路径 (设计期 .frx / LoadPictureFromFile)
 * 只把 HBITMAP/HICON 存在 VB6_Picture 属性里。以前 vb6_GetControlPicture 直接
 * 把这个裸句柄交出去 ⇒ 下游 vb6_ComGetProp 把它当 IDispatch，
 * vb6_ComIsDispatchable 判否 ⇒ `property "Handle" not found` ⇒ 返回 0
 * ⇒ ImageList.FListImagesAdd 里 `ElseIf Picture.Handle = NULL_PTR Then
 *    Err.Raise 35607` ⇒ 未处理错误，程序整只退出 (ComCtlsDemo Command2 实测)。
 *
 * 这里用 OleCreatePictureIndirect 把裸句柄包成真 IPictureDisp 并按窗口缓存:
 *   fOwn = FALSE —— 句柄仍归控件所有 (替换/清空/WM_DESTROY 时由控件销毁)，
 *   包装对象只是借用，不会二次 DeleteObject。
 *   缓存的那份引用带**一枚保险引用**: 发码层对 `Set <控件>.Picture = Nothing`
 *   历史性地发成 `vb6_ReleaseObject((void**)(&(void*){vb6_GetControlPicture(..)}))`
 *   (借用引用被 Release)，多留一枚可吸收这次过度释放而不让缓存指针悬空；
 *   保险引用在替换/清空/销毁时与缓存引用一并归还。
 */
static IPictureDisp* vb6_WrapGdiHandleAsPictureDisp(HWND hw, HANDLE hGdi) {
    if (!hw || !hGdi) return NULL;
    IPictureDisp* pDisp = (IPictureDisp*)GetPropW(hw, L"VB6_IPictureDisp");
    if (pDisp) return pDisp;

    int picType = (int)(INT_PTR)GetPropW(hw, L"VB6_PictureType");
    DWORD objType = GetObjectType((HGDIOBJ)hGdi);

    PICTDESC pd;
    memset(&pd, 0, sizeof(pd));
    pd.cbSizeofstruct = sizeof(pd);
    if (picType == 3 /*PICTYPE_ICON*/) {
        pd.picType = PICTYPE_ICON;
        pd.icon.hicon = (HICON)hGdi;
    } else if (objType == OBJ_ENHMETAFILE) {
        pd.picType = PICTYPE_ENHMETAFILE;
        pd.emf.hemf = (HENHMETAFILE)hGdi;
    } else if (objType == OBJ_METAFILE) {
        pd.picType = PICTYPE_METAFILE;
        pd.wmf.hmeta = (HMETAFILE)hGdi;
        pd.wmf.xExt = 0;
        pd.wmf.yExt = 0;
    } else {
        pd.picType = PICTYPE_BITMAP;
        pd.bmp.hbitmap = (HBITMAP)hGdi;
    }

    static int oleInitedPic = 0;
    if (!oleInitedPic) {
        if (SUCCEEDED(OleInitialize(NULL))) oleInitedPic = 1;
        else { CoInitialize(NULL); oleInitedPic = 2; }
    }

    /* IID_IPictureDisp = {7BF80981-BF32-101A-8BBB-00AA00300CAB}
     * 与 vb6forms_picture.c 的 OleLoadPicture 同一枚本地定义 (本 TU 的头文件链
     * 不保证带出该符号)。 */
    static const GUID local_IID_IPictureDisp =
        {0x7BF80981, 0xBF32, 0x101A, {0x8B, 0xBB, 0x00, 0xAA, 0x00, 0x30, 0x0C, 0xAB}};

    IPictureDisp* pNew = NULL;
    HRESULT hr = OleCreatePictureIndirect(&pd, &local_IID_IPictureDisp, FALSE,
                                          (void**)&pNew);
    if (FAILED(hr) || !pNew) return NULL;
    /* 登进 Picture 注册表 (Fix P-BMP-3D): 这样 `Set 另一枚控件.Picture = 本控件.Picture`
     * 时 vb6_SetControlPicture 能认出这是 COM 对象而不是 GDI 句柄，正确走 FromCom。 */
    vb6_PictureRegister((void*)pNew);
    /* 缓存引用 + 保险引用 (见上方注释) */
    pNew->lpVtbl->AddRef(pNew);
    if (!SetPropW(hw, L"VB6_IPictureDisp", (HANDLE)pNew)) {
        pNew->lpVtbl->Release(pNew);
        pNew->lpVtbl->Release(pNew);
        return NULL;
    }
    return pNew;
}

/* 存一枚 IPictureDisp 到窗口: 接管调用方的 QI 引用, 再加一枚保险引用 ——
 * 窗口属性上始终持有 2 枚引用 (缓存 + 保险), 替换/清空时一并归还两枚。
 * b915: 以前 Store 只 AddRef 一次 (+保险) 后调用方又 Release 一次自己 QI 来的引用,
 * 属性里实际只剩 1 枚, 而替换/清空却 Release 两枚 → 每 tick 少一枚引用计数,
 * 同一 StdPicture 对象被提前释放, VB6_IPicture 变悬垂指针, ImagePaintHelper
 * 调 get_Width 时在已复用堆块上崩溃 (C3_OCX_NO_DLGMSG=1 下 vkTimer 一跑就 0xC0000374/AV)。 */
static void vb6_StorePictureDisp(HWND hw, IPictureDisp* pDisp) {
    if (!hw) { if (pDisp) pDisp->lpVtbl->Release(pDisp); return; }
    IPictureDisp* pOld = (IPictureDisp*)GetPropW(hw, L"VB6_IPictureDisp");
    if (pDisp) {
        pDisp->lpVtbl->AddRef(pDisp);   /* 保险引用: 调用方的 QI 引用直接归缓存 + 这枚保险 = 2 */
        if (!SetPropW(hw, L"VB6_IPictureDisp", (HANDLE)pDisp)) {
            pDisp->lpVtbl->Release(pDisp);   /* 保险 */
            pDisp->lpVtbl->Release(pDisp);   /* 调用方移交的 QI 引用 */
            return;
        }
    } else {
        if (!SetPropW(hw, L"VB6_IPictureDisp", (HANDLE)NULL)) return;
    }
    if (pOld) { pOld->lpVtbl->Release(pOld); pOld->lpVtbl->Release(pOld); }
}

/* 归还并清掉窗口上的 IPictureDisp 缓存 (缓存引用 + 保险引用)。 */
static void vb6_ClearPictureDisp(HWND hw) {
    if (!hw) return;
    IPictureDisp* pOld = (IPictureDisp*)GetPropW(hw, L"VB6_IPictureDisp");
    if (pOld) {
        RemovePropW(hw, L"VB6_IPictureDisp");
        pOld->lpVtbl->Release(pOld);
        pOld->lpVtbl->Release(pOld);
    }
}

void* vb6_GetControlPicture(void* hwnd) {
    if (!hwnd) return NULL;
    HWND hw = (HWND)hwnd;
    /* If a COM IPictureDisp was stored via SetControlPictureFromCom, return the
     * borrowed COM pointer so callers (e.g. Clipboard.SetData) can QI/use it.
     * The caller must NOT Release this borrowed reference. */
    IPictureDisp* pDisp = (IPictureDisp*)GetPropW(hw, L"VB6_IPictureDisp");
    if (pDisp) return (void*)pDisp;
    /* Fix <Command2>: 裸 GDI 句柄也要包成真 IPictureDisp 再交出去 ——
       VB 侧 `Picture As IPictureDisp` 是对象，交裸句柄会让下游 COM 读全部
       "not found" (实测 ImageList.FListImagesAdd → Err.Raise 35607 → 退出)。 */
    HANDLE hProp = GetPropW(hw, L"VB6_Picture");
    if (hProp) return (void*)vb6_WrapGdiHandleAsPictureDisp(hw, hProp);
    return NULL;
}

void vb6_SetControlPicture(void* hwnd, void* hPicture) {
    if (!hwnd) return;
    HWND hw = (HWND)hwnd;
    
    /* Picture 双支持 (Fix P-BMP-3D): 本管线 LoadPicture 产出的 COM IPicture*
     * 走 COM 子类化渲染路径; 原始 GDI 句柄 (设计期 frx/资源/API) 走经典
     * STATIC 路径。二者在 vb6rtl_com.c 的注册表里可安全区分。 */
    if (hPicture && vb6_PictureIsRegistered(hPicture)) {
        vb6_SetControlPictureFromCom(hwnd, hPicture);
        return;
    }
    /* A raw handle is replacing any COM IPicture set earlier via
     * SetControlPictureFromCom. Release the retained COM reference so it
     * doesn't leak and won't be used by the subclass. */
    vb6_ZoomInvalidate(hw);
    IPicture* pOldCom = (IPicture*)GetPropW(hw, L"VB6_IPicture");
    if (pOldCom) {
        pOldCom->lpVtbl->Release(pOldCom);
        RemovePropW(hw, L"VB6_IPicture");
    }
    /* Fix <Command2>: 句柄换了，先前懒包出来的 IPictureDisp 缓存作废
     * (它借用的是旧句柄)，连保险引用一并归还。 */
    vb6_ClearPictureDisp(hw);

    /* 账 #305 第四百十九刀 (blade-425): 先定 picture kind, 再一起写 props + style +
     * STM_SETIMAGE, 三处**同一条判定**。VB6_PictureType 供 vb6_ImagePaintHelper
     * 分支用 (1=bitmap, 3=icon, 4=enhmetafile); 之前硬写 1, 于是 HICON 走到 helper
     * 的 objType==OBJ_BITMAP 那支判 false 后 picType==3 又不等, 什么都不画 →
     * McListBox Hybrid frmListBox.Image1 (32x32 蓝色徽标) 空白。 */
    extern int32_t vb6_QueryPictureKind(void* hPicture);
    #define VB6_PIC_KIND_UNKNOWN_L   0
    #define VB6_PIC_KIND_BITMAP_L    1
    #define VB6_PIC_KIND_ICON_L      2
    #define VB6_PIC_KIND_EMF_L       3
    int32_t kind = VB6_PIC_KIND_UNKNOWN_L;
    if (hPicture) {
        kind = vb6_QueryPictureKind(hPicture);
        if (kind == VB6_PIC_KIND_UNKNOWN_L) {
            DWORD ot = GetObjectType((HANDLE)hPicture);
            if (ot == OBJ_BITMAP) kind = VB6_PIC_KIND_BITMAP_L;
            else if (ot == OBJ_ENHMETAFILE) kind = VB6_PIC_KIND_EMF_L;
            else kind = VB6_PIC_KIND_BITMAP_L;   /* 保底: 与改前一致 */
        }
    }
    /* VB6_PictureType: 1=bitmap, 3=icon, 4=enhmetafile (与 vb6forms_picture_prop.c:
     * helper 里 picType==3 / objType==OBJ_ENHMETAFILE 那两条判据对齐)。 */
    int picTypeProp = (kind == VB6_PIC_KIND_ICON_L) ? 3
                    : (kind == VB6_PIC_KIND_EMF_L)  ? 4
                    : 1;

    /* Store the picture handle and type */
    SetPropW(hw, L"VB6_Picture", (HANDLE)hPicture);
    SetPropW(hw, L"VB6_PictureType", (HANDLE)(INT_PTR)picTypeProp);
    
    /* Apply to the control */
    WCHAR className[256] = {0};
    GetClassNameW(hw, className, 256);
    
    HDC arRaw = (HDC)GetPropW(hw, L"VB6_AutoRedrawDC");
    if (wcsicmp(className, L"STATIC") == 0 && !arRaw) {
        /* STATIC 承载 Picture, 依 kind 分派 SS_* + STM_SETIMAGE。 */
        if (hPicture) {
            LONG style = GetWindowLongW(hw, GWL_STYLE);
            style &= ~(SS_BITMAP | SS_ICON | SS_ENHMETAFILE);
            WPARAM imgKind;
            if (kind == VB6_PIC_KIND_BITMAP_L) {
                style |= SS_BITMAP | SS_CENTERIMAGE;
                imgKind = IMAGE_BITMAP;
            } else if (kind == VB6_PIC_KIND_ICON_L) {
                style |= SS_ICON;
                imgKind = IMAGE_ICON;
            } else { /* ENHMETAFILE 或未知 */
                style |= SS_ENHMETAFILE;
                imgKind = IMAGE_ENHMETAFILE;
            }
            SetWindowLongW(hw, GWL_STYLE, style);
            SendMessageW(hw, STM_SETIMAGE, imgKind, (LPARAM)hPicture);
        } else {
            /* Clear picture */
            LONG style = GetWindowLongW(hw, GWL_STYLE);
            style &= ~(SS_BITMAP | SS_ICON | SS_ENHMETAFILE);
            SetWindowLongW(hw, GWL_STYLE, style);
            SendMessageW(hw, STM_SETIMAGE, (WPARAM)IMAGE_BITMAP, (LPARAM)NULL);
            SendMessageW(hw, STM_SETIMAGE, (WPARAM)IMAGE_ICON, (LPARAM)NULL);
        }
        InvalidateRect(hw, NULL, TRUE);
    }

    vb6_MirrorPictureToAutoRedraw(hw);
    /* b915: AutoRedraw 控件 (有 ARDC) 不走 STATIC/STM_SETIMAGE 同步上屏，
     * 只镜像进记忆位图并无擦除地标脏，WM_PAINT 从 ARDC 整幅贴出 → 无白闪。 */
    if (arRaw) InvalidateRect(hw, NULL, FALSE);

    /* AutoSize: if enabled, resize to fit picture */
    int autoSize = vb6_GetPictureAutoSize(hwnd);
    if (autoSize && hPicture) {
        BITMAP bm;
        HBITMAP hBmp = (HBITMAP)hPicture;
        if (GetObjectW(hBmp, sizeof(bm), &bm) != 0) {
            SetWindowPos(hw, NULL, 0, 0, bm.bmWidth, bm.bmHeight,
                SWP_NOMOVE | SWP_NOZORDER);
            vb6_AutoRedrawRefit(hwnd);   /* ARDC 还是设计期小图 → 按新客户区重建 (Fix c3-menu3d) */
            vb6_MirrorPictureToAutoRedraw(hw);   /* 上面第 132 行那次镜像画在旧小图上,
                                                    refit 清掉了 → 按新尺寸重画一遍 */
        }
    }
}


// Set Picture from COM IPictureDisp object (e.g. ImageList1.ListImages(i).Picture)
// IPictureDisp::get_Handle returns OLE_HANDLE (HBITMAP for bitmap type)
//
// All COM picture types are rendered directly via the retained IPicture COM
// pointer in the Image subclass (vb6_ImageSubclassProc). We do NOT convert
// metafiles to bitmaps here — that was the broken "control -> bitmap" path.
// VB6_Picture still keeps the native handle for legacy raw-handle callers.
void vb6_SetControlPictureFromCom(void* hwnd, void* pPictureDisp) {
    if (!hwnd) return;
    HWND hw = (HWND)hwnd;
    

    /* NULL COM setter clears the picture (release COM ref + clear props). */
    if (!pPictureDisp) {
        vb6_ZoomInvalidate(hw);
        IPicture* pOld = (IPicture*)GetPropW(hw, L"VB6_IPicture");
        if (pOld) {
            pOld->lpVtbl->Release(pOld);
            RemovePropW(hw, L"VB6_IPicture");
        }
        vb6_ClearPictureDisp(hw);
        SetPropW(hw, L"VB6_Picture", (HANDLE)NULL);
        SetPropW(hw, L"VB6_PictureType", (HANDLE)0);
        InvalidateRect(hw, NULL, TRUE);
        return;
    }

    HRESULT hr;
    /* IPictureDisp and IPicture are separate interfaces.
     * IPictureDisp inherits IDispatch, IPicture inherits IUnknown.
     * Must QI for IID_IPicture from IPictureDisp pointer. */
    IPicture* pPic = NULL;
    IUnknown* pUnk = (IUnknown*)pPictureDisp;
    hr = pUnk->lpVtbl->QueryInterface(pUnk, &IID_IPicture, (void**)&pPic);
    if (FAILED(hr) || !pPic) return;

    OLE_HANDLE hOle = 0;
    SHORT nType = 0;
    // Get picture type: 1=Bitmap, 2=Metafile, 3=Icon, 4=Enhanced Metafile
    hr = pPic->lpVtbl->get_Type(pPic, &nType);
    if (FAILED(hr)) { pPic->lpVtbl->Release(pPic); return; }
    hr = pPic->lpVtbl->get_Handle(pPic, &hOle);
    if (FAILED(hr)) { pPic->lpVtbl->Release(pPic); return; }
    

    /* QI already acquired the new reference, including self-assignment.
     * Transfer that reference to the control and release exactly one old ref. */
    vb6_ZoomInvalidate(hw);
    IPicture* pOld = (IPicture*)GetPropW(hw, L"VB6_IPicture");
    if (!SetPropW(hw, L"VB6_IPicture", (HANDLE)pPic)) {
        pPic->lpVtbl->Release(pPic);
        return;
    }
    if (pOld) pOld->lpVtbl->Release(pOld);

    /* Fix <Command2>: 同时存一份真 IPictureDisp (QI 自传入指针)，让
     * vb6_GetControlPicture 交出去的是 IDispatch 而不是 IPicture* ——
     * 两者的 vtable 槽位不同，把 IPicture* 当 IDispatch 用会让
     * GetIDsOfNames 落到 IPicture::get_Type 上 (槽 5) 造成类型混淆。 */
    {
        static const GUID local_IID_IPictureDisp2 =
            {0x7BF80981, 0xBF32, 0x101A, {0x8B, 0xBB, 0x00, 0xAA, 0x00, 0x30, 0x0C, 0xAB}};
        IPictureDisp* pDispIn = NULL;
        HRESULT hrD = pUnk->lpVtbl->QueryInterface(pUnk, &local_IID_IPictureDisp2,
                                                   (void**)&pDispIn);
        if (SUCCEEDED(hrD) && pDispIn) {
            vb6_StorePictureDisp(hw, pDispIn);   /* 接管这里 QI 得到的引用 + 一枚保险 */
        }
    }

    /* Keep the native handle for legacy raw-handle callers (GetControlPicture
     * falls back to this when no COM pointer is stored). */
    SetPropW(hw, L"VB6_Picture", (HANDLE)(UINT_PTR)hOle);
    SetPropW(hw, L"VB6_PictureType", (HANDLE)(INT_PTR)nType);

    /* The retained QI reference keeps the native handle alive for painting. */

    /* All COM picture types route through the Image subclass for rendering.
     * Remove the default STATIC bitmap/icon/emf rendering styles so WM_PAINT is
     * fully owned by our subclass.
     * 账 <transparency>: **窗体不是 STATIC**, 子类会吞掉生成 WM_PAINT 的
     * AutoRedraw 上屏分支 (见 vb6_IsFormHostWindow 注释)。只在窗体确实有
     * AutoRedraw 记忆表面时跳过; 没有表面 (AutoRedraw=False) 的窗体仍走老的
     * 子类上屏路径, 否则 `Form.Picture = LoadPicture(...)` 会被静默丢掉。 */
    int fIsFormHost = vb6_IsFormHostWindow(hw);
    int fFormAutoRedraw = fIsFormHost
        && GetPropW(hw, L"VB6_AutoRedrawDC") != NULL;
    if (!fFormAutoRedraw) {
        LONG style = GetWindowLongW(hw, GWL_STYLE);
        style &= ~(SS_BITMAP | SS_ICON | SS_ENHMETAFILE | SS_CENTERIMAGE);
        SetWindowLongW(hw, GWL_STYLE, style);
    }

    /* AutoSize (Fix P-BMP-3D): 与原始句柄路径同口径 —— PictureBox/Image 设
     * AutoSize=True 时, 指派图片后控件缩放到图片本征尺寸 (VB6 行为)。 */
    if (nType == 1 /* PICTYPE_BITMAP */ && vb6_GetPictureAutoSize(hwnd)) {
        BITMAP bm;
        if (GetObjectW((HBITMAP)(UINT_PTR)hOle, sizeof(bm), &bm) != 0) {
            SetWindowPos(hw, NULL, 0, 0, bm.bmWidth, bm.bmHeight,
                SWP_NOMOVE | SWP_NOZORDER);
            vb6_AutoRedrawRefit(hwnd);   /* ARDC 还是设计期小图 → 按新客户区重建 */
        }
    }

    if (!fFormAutoRedraw) vb6_InstallImageSubclass(hwnd);
    InvalidateRect(hw, NULL, GetPropW(hw, L"VB6_AutoRedrawDC") ? FALSE : TRUE);

    /* Fix <c3-menu3d>: COM 路径的 AutoRedraw 镜像缺位。PictureBox 设 Visible=False
     * (3DMenu Form_Load 里 With ImgMenu(i) : .Visible=False) 时 WM_PAINT 永不触发,
     * 子类里的 arMirror 分支 (WM_PAINT 尾部) 没机会跑, 而 RuotaMenu 用
     * ImgMenu(Num).hdc (= VB6_AutoRedrawDC) 作 TransBltNow 源 → 合成出来恒空。
     * 原句柄路径 (vb6_SetControlPicture) 第 110 行已调用本镜像; COM 路径在装完
     * 子类后同样主动画一遍进记忆 DC。屏上路径 (WM_PAINT/WM_PRINTCLIENT) 照旧。
     * 账 <transparency>: 窗体上这张 Picture 往往就是 AutoRedraw 位图本身, 镜像是把
     * 位图画回自己 (整幅被 BackColor 盖掉再自绘) —— 窗体路径由 vb6_FormSetPictureProp
     * 单步渲染进 ARDC, 这里必须跳过。 */
    if (!fFormAutoRedraw) vb6_MirrorPictureToAutoRedraw(hw);
    {   HDC arDbg = (HDC)GetPropW(hw, L"VB6_AutoRedrawDC");
        IPicture* pDbg = (IPicture*)GetPropW(hw, L"VB6_IPicture");
        
    }
  }
int vb6_GetPictureAutoSize(void* hwnd) {
    if (!hwnd) return 0;
    HANDLE hProp = GetPropW((HWND)hwnd, L"VB6_AutoSize");
    if (hProp) return (int)(INT_PTR)hProp;
    return 0;
}

void vb6_SetPictureAutoSize(void* hwnd, int autoSize) {
    if (!hwnd) return;
    SetPropW((HWND)hwnd, L"VB6_AutoSize", (HANDLE)(INT_PTR)autoSize);
}
// ============================================================
// P17.2: Image.Stretch property + WM_PAINT subclass (StretchBlt)
// ============================================================

int vb6_GetImageStretch(void* hwnd) {
    if (!hwnd) return 0;
    HANDLE hProp = GetPropW((HWND)hwnd, L"VB6_Stretch");
    return hProp ? (int)(INT_PTR)hProp : 0;
}

void vb6_SetImageStretch(void* hwnd, int stretch) {
    if (!hwnd) return;
    HWND hw = (HWND)hwnd;
    SetPropW(hw, L"VB6_Stretch", (HANDLE)(INT_PTR)stretch);
    if (stretch) {
        vb6_InstallImageSubclass(hwnd);
    }
    InvalidateRect(hw, NULL, TRUE);
}

// ============================================================
// Fix <vbeclipse> 2026-10-06: Picture 的现代 RGBA 透明绘制。
// 旧路径 (IPicture::Render / BitBlt) 不认 32bpp 的 alpha 通道 —— PNG/WebP 的
// 透明区被白底 (子类先 FillRect 白) 或底色顶掉。这里把位图取成 32bpp 自上而下
// DIB 做判定:
//   · alpha 全 0   → 整张透明, 什么都不画;
//   · alpha 全 255 → 完全不透明, 回调用方原路径 (BitBlt/Render 更快更准);
//   · 其余        → AlphaBlend(AC_SRC_ALPHA)。GDI+/OleLoadPicture 的产物是预乘
//     (PARGB); 若扫到 RGB>A 的像素说明数据是直通 alpha, 先行预乘再画。
// msimg32 按需 LoadLibrary (与 winmm/timeSetEvent 同纪律, 不新增 import lib)。
// 返回 1 = 已按 alpha 画完; 0 = 走不了 alpha 路径 (调用方回落)。
// ============================================================
typedef BOOL (WINAPI *vb6_pfnAlphaBlendT)(HDC, LONG, LONG, LONG, LONG, HDC, LONG, LONG, LONG, LONG, BLENDFUNCTION);
static vb6_pfnAlphaBlendT vb6_pAlphaBlend = NULL;
static int vb6_abProbed = 0;

static vb6_pfnAlphaBlendT vb6_AlphaBlendProc(void) {
    if (!vb6_abProbed) {
        vb6_abProbed = 1;
        HMODULE h = LoadLibraryW(L"msimg32.dll");
        if (h) vb6_pAlphaBlend = (vb6_pfnAlphaBlendT)(void*)GetProcAddress(h, "AlphaBlend");
    }
    return vb6_pAlphaBlend;
}

int vb6_DrawBitmapAlpha(void* hdcV, void* hBmpV, int dstX, int dstY, int dstW, int dstH) {
    HDC hdc = (HDC)hdcV;
    HBITMAP hBmp = (HBITMAP)hBmpV;
    BITMAP bm;
    if (!hdc || !hBmp || GetObjectW(hBmp, sizeof(bm), &bm) == 0) return 0;
    if (getenv("C3_ALPHA_TRACE"))
        fprintf(stderr, "[ALPHA] entry bpp=%d %dx%d\n", bm.bmBitsPixel, bm.bmWidth, bm.bmHeight);
    if (bm.bmBitsPixel != 32) return 0;
    int w = bm.bmWidth, h = bm.bmHeight > 0 ? bm.bmHeight : -bm.bmHeight;
    if (w <= 0 || h <= 0 || dstW <= 0 || dstH <= 0) return 0;

    BITMAPINFO bmi; memset(&bmi, 0, sizeof(bmi));
    bmi.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
    bmi.bmiHeader.biWidth = w;
    bmi.bmiHeader.biHeight = -h;   /* top-down */
    bmi.bmiHeader.biPlanes = 1;
    bmi.bmiHeader.biBitCount = 32;
    bmi.bmiHeader.biCompression = BI_RGB;

    size_t bytes = (size_t)w * h * 4;
    unsigned char* buf = (unsigned char*)malloc(bytes);
    if (!buf) return 0;
    HDC scr = GetDC(NULL);
    int got = GetDIBits(scr, hBmp, 0, h, buf, &bmi, DIB_RGB_COLORS);
    ReleaseDC(NULL, scr);
    if (!got) { free(buf); return 0; }

    /* alpha 统计: 全 0 / 全 255 / 部分透明; RGB>A ⇒ 直通 alpha, 需预乘 */
    int allZero = 1, allFF = 1, needPreMul = 0;
    size_t n = (size_t)w * h;
    for (size_t i = 0; i < n; i++) {
        const unsigned char* px = buf + i * 4;   /* BGRA */
        unsigned char a = px[3];
        if (a != 0) allZero = 0;
        if (a != 0xFF) allFF = 0;
        if (a < 255 && (px[0] > a || px[1] > a || px[2] > a)) needPreMul = 1;
        if (!allZero && !allFF && needPreMul) break;
    }
    if (getenv("C3_ALPHA_TRACE"))
        fprintf(stderr, "[ALPHA] %dx%d allZero=%d allFF=%d needPreMul=%d\n", w, h, allZero, allFF, needPreMul);
    if (getenv("C3_ALPHA_TRACE")) {
        const unsigned char* pl = buf + (size_t)(10 * w + 10) * 4;
        const unsigned char* pr = buf + (size_t)(10 * w + (w - 5)) * 4;
        fprintf(stderr, "[ALPHA] pxL BGR A=%d,%d,%d A=%u | pxR A=%d,%d,%d A=%u\n",
                pl[2], pl[1], pl[0], pl[3], pr[2], pr[1], pr[0], pr[3]);
    }
    /* alpha 全 0: 两种可能 —— (a) 真·全透明 PNG; (b) 32bpp BI_RGB, alpha 字节
     * 从未写入 (GDI/OleLoadPicture 产物的常态, GetDIBits 读回全 0)。后者 RGB 是
     * 实打实的 (3DMenu 图标角=FAE4E4 trsp 色实测), 按"整张透明"丢弃会让整个
     * PictureBox 的 ARDC 恒 BackColor → 环格全空 → 白窗 (Fix <c3-menu3d>)。
     * VB6 的 BitBlt 从不看 alpha —— 全 0 一律按不透明回落原路径, 透明色交给
     * 调用方 (TransBltNow 按角像素色键) 处理, 与金标准同口径。 */
    if (allZero) { free(buf); return 0; }   /* 无 alpha 信息: 回落不透明原路径 */
    if (allFF)   { free(buf); return 0; }   /* 完全不透明: 原路径足够 */

    if (needPreMul) {
        for (size_t i = 0; i < n; i++) {
            unsigned char* px = buf + i * 4;
            unsigned a = px[3];
            px[0] = (unsigned char)(px[0] * a / 255);
            px[1] = (unsigned char)(px[1] * a / 255);
            px[2] = (unsigned char)(px[2] * a / 255);
        }
    }

    void* bits = NULL;
    HBITMAP hDib = CreateDIBSection(NULL, &bmi, DIB_RGB_COLORS, &bits, NULL, 0);
    if (!hDib || !bits) { if (hDib) DeleteObject(hDib); free(buf); return 0; }
    memcpy(bits, buf, bytes);
    free(buf);

    HDC memDC = CreateCompatibleDC(hdc);
    if (!memDC) { DeleteObject(hDib); return 0; }
    HGDIOBJ old = SelectObject(memDC, hDib);
    int drawn = 0;
    vb6_pfnAlphaBlendT pAB = vb6_AlphaBlendProc();
    if (pAB) {
        BLENDFUNCTION bf;
        bf.BlendOp = AC_SRC_OVER;
        bf.BlendFlags = 0;
        bf.SourceConstantAlpha = 255;
        bf.AlphaFormat = AC_SRC_ALPHA;
        drawn = pAB(hdc, dstX, dstY, dstW, dstH, memDC, 0, 0, w, h, bf);
    }
    SelectObject(memDC, old);
    DeleteDC(memDC);
    DeleteObject(hDib);
    return drawn ? 1 : 0;
}

/* 图片自然尺寸 (px): HIMETRIC -> 目标 DC 的像素。折算公式只住在 vb6_HimetricToPxOnDc
 * (本文件里就这两枚调用), 非 Stretch 的 Picture 绘制与窗体 PaintPicture 的默认宽高共用 —
 * 后者以前自己再抄一遍, check_statusbar_panel_hm 的 R9-PICTURE-ONDCC 会数成 4 枚。 */
static void vb6_FPP_naturalSizeOnDc(IPicture* pPic, HDC dc, int* outW, int* outH) {
    OLE_XSIZE_HIMETRIC hmW = 0;
    OLE_YSIZE_HIMETRIC hmH = 0;
    if (outW) *outW = 0;
    if (outH) *outH = 0;
    if (!pPic || !dc) return;
    pPic->lpVtbl->get_Width(pPic, &hmW);
    pPic->lpVtbl->get_Height(pPic, &hmH);
    if (outW) *outW = vb6_HimetricToPxOnDc((int)hmW, GetDeviceCaps(dc, LOGPIXELSX));
    if (outH) *outH = vb6_HimetricToPxOnDc((int)hmH, GetDeviceCaps(dc, LOGPIXELSY));
}

/* ============================================================
 * b998: Zoom raster layer (screen DC only)
 * ------------------------------------------------------------
 * Division of labour:
 *   IPicture::Render is ONLY the decoder + native painter for metafiles and
 *   printer DCs (where the printer driver does the stretching).
 *   For bitmap/icon zoom on a screen DC (Stretch / Zoom / PaintPicture):
 *     load   - get_Type dispatch; Render once into a native-size 32bpp
 *              top-down DIB (master); never touch IPicture again.
 *     zoom   - resample master -> single target-size cache.
 *     paint  - BitBlt 1:1 from cache + scroll offset (zero per-frame scaling).
 *   Quality tiers: 0=fast (SSE2 bilinear / COLORONCOLOR fallback),
 *                  1=HALFTONE baseline,
 *                  2=GDI+ HighQualityBicubic or SSE2 Catmull-Rom bicubic
 *                    (zero-dependency software fallback, never HALFTONE
 *                     when SSE2 is present),
 *                  3=nearest neighbour (exact integer 2x/3x pixel art).
 *   b999 additions: 8-slot LRU resampled cache keyed by (size, quality,
 *     source sub-rect); source fingerprint detects in-place pixel edits
 *     on the same IPicture handle and re-decodes the master.
 *   Interaction: continuous zoom inside 150ms uses fast; a 160ms one-shot
 *   timer refines to high quality when zooming pauses.
 * ============================================================ */
#define VB6_ZOOM_TIMER_ID  0x5A98u
#define VB6_ZOOM_REFINE_MS 150u
#define VB6_ZOOM_Q_FAST      0
#define VB6_ZOOM_Q_HALFTONE  1
#define VB6_ZOOM_Q_HIGH      2
#define VB6_ZOOM_Q_NEAREST   3
#define VB6_ZOOM_MAX_CACHE   8
#define VB6_ZOOM_MAX_TAPS   4
#define VB6_ZOOM_WQP     1024

typedef struct vb6_ZoomCacheSlot {
    HBITMAP bmp;        /* resampled 32bpp top-down DIB */
    int w, h, q;
    int srcX, srcY, srcW, srcH;
    DWORD lastUse;
} vb6_ZoomCacheSlot;

typedef struct vb6_ZoomTap {
    int idx[VB6_ZOOM_MAX_TAPS];
    short w[VB6_ZOOM_MAX_TAPS];
} vb6_ZoomTap;

typedef struct vb6_ZoomRaster {
    void* srcPic;        /* IPicture* identity (lifetime owned by VB6_IPicture) */
    HBITMAP master;      /* 32bpp top-down DIB, native pixel size */
    void* masterBits;    /* writable DIB bits for software resampler */
    int natW, natH, masterBpp;
    int hasAlpha;
    HBITMAP cache;       /* active slot bmp (mirror for 1:1 BitBlt) */
    int cacheW, cacheH, cacheQ;
    int srcX, srcY, srcW, srcH;
    int dstW, dstH, useScroll;
    int scrollX, scrollY;
    DWORD lastZoomMs;
    int pendingHigh;
    /* b999: multi-tier LRU cache + source-pixel fingerprint */
    vb6_ZoomCacheSlot slots[VB6_ZOOM_MAX_CACHE];
    int activeSlot, useClock, lastCacheHit, lastSseTaps;
    int cacheHits, cacheMisses, redecs;
    void* sigHandle;
    int sigW, sigH, sigChecked;
    unsigned sigHash;
} vb6_ZoomRaster;

typedef struct vb6_GdiplusStartupInputT {
    UINT32 GdiplusVersion;
    void* DebugEventCallback;
    BOOL SuppressBackgroundThread;
    BOOL SuppressExternalCodecs;
} vb6_GdiplusStartupInputT;

typedef int  (WINAPI *vb6_pfnGdiplusStartup)(ULONG_PTR*, const vb6_GdiplusStartupInputT*, void*);
typedef void (WINAPI *vb6_pfnGdiplusShutdown)(ULONG_PTR);
typedef int  (WINAPI *vb6_pfnGdipCreateFromHDC)(HDC, void**);
typedef int  (WINAPI *vb6_pfnGdipDeleteGraphics)(void*);
typedef int  (WINAPI *vb6_pfnGdipCreateBitmapFromHBITMAP)(HBITMAP, HPALETTE, void**);
typedef int  (WINAPI *vb6_pfnGdipDisposeImage)(void*);
typedef int  (WINAPI *vb6_pfnGdipSetInterpolationMode)(void*, int);
typedef int  (WINAPI *vb6_pfnGdipSetSmoothingMode)(void*, int);
typedef int  (WINAPI *vb6_pfnGdipSetPixelOffsetMode)(void*, int);
typedef int  (WINAPI *vb6_pfnGdipSetCompositingMode)(void*, int);
typedef int  (WINAPI *vb6_pfnGdipDrawImageRectRectI)(void*, void*, int, int, int, int,
                                                     int, int, int, int, int,
                                                     void*, void*, void*);
static struct {
    int probed, ok;
    ULONG_PTR token;
    vb6_pfnGdiplusStartup startup;
    vb6_pfnGdiplusShutdown shutdown;
    vb6_pfnGdipCreateFromHDC createFromHdc;
    vb6_pfnGdipDeleteGraphics deleteGraphics;
    vb6_pfnGdipCreateBitmapFromHBITMAP bitmapFromHbitmap;
    vb6_pfnGdipDisposeImage disposeImage;
    vb6_pfnGdipSetInterpolationMode setInterp;
    vb6_pfnGdipSetSmoothingMode setSmooth;
    vb6_pfnGdipSetPixelOffsetMode setPixelOffset;
    vb6_pfnGdipSetCompositingMode setCompositing;
    vb6_pfnGdipDrawImageRectRectI drawRectI;
} g_vb6ZoomGdiPlus;

static void vb6_ZoomGdiPlusInit(void) {
    HMODULE h;
    if (getenv("C3_NO_ZOOM_GDIPLUS")) return;
    if (g_vb6ZoomGdiPlus.probed) return;
    g_vb6ZoomGdiPlus.probed = 1;
    h = LoadLibraryW(L"gdiplus.dll");
    if (!h) return;
#define VB6_GP_LOAD(field, name) g_vb6ZoomGdiPlus.field = (vb6_pfn##name)(void*)GetProcAddress(h, #name)
    VB6_GP_LOAD(startup, GdiplusStartup);
    VB6_GP_LOAD(shutdown, GdiplusShutdown);
    VB6_GP_LOAD(createFromHdc, GdipCreateFromHDC);
    VB6_GP_LOAD(deleteGraphics, GdipDeleteGraphics);
    VB6_GP_LOAD(bitmapFromHbitmap, GdipCreateBitmapFromHBITMAP);
    VB6_GP_LOAD(disposeImage, GdipDisposeImage);
    VB6_GP_LOAD(setInterp, GdipSetInterpolationMode);
    VB6_GP_LOAD(setSmooth, GdipSetSmoothingMode);
    VB6_GP_LOAD(setPixelOffset, GdipSetPixelOffsetMode);
    VB6_GP_LOAD(setCompositing, GdipSetCompositingMode);
    VB6_GP_LOAD(drawRectI, GdipDrawImageRectRectI);
#undef VB6_GP_LOAD
    if (g_vb6ZoomGdiPlus.startup && g_vb6ZoomGdiPlus.createFromHdc
        && g_vb6ZoomGdiPlus.bitmapFromHbitmap && g_vb6ZoomGdiPlus.drawRectI) {
        vb6_GdiplusStartupInputT in;
        memset(&in, 0, sizeof(in));
        in.GdiplusVersion = 1;
        if (g_vb6ZoomGdiPlus.startup(&g_vb6ZoomGdiPlus.token, &in, NULL) == 0)
            g_vb6ZoomGdiPlus.ok = 1;
    }
}

static HBITMAP vb6_ZoomMakeDib(int w, int h, void** outBits) {
    BITMAPINFO bmi;
    memset(&bmi, 0, sizeof(bmi));
    bmi.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
    bmi.bmiHeader.biWidth = w;
    bmi.bmiHeader.biHeight = -h;   /* top-down */
    bmi.bmiHeader.biPlanes = 1;
    bmi.bmiHeader.biBitCount = 32;
    bmi.bmiHeader.biCompression = BI_RGB;
    return CreateDIBSection(NULL, &bmi, DIB_RGB_COLORS, outBits, NULL, 0);
}

/* b999: 8-slot LRU resampled-cache helpers. */
static void vb6_ZoomClearCaches(vb6_ZoomRaster* r) {
    int i;
    if (!r) return;
    for (i = 0; i < VB6_ZOOM_MAX_CACHE; i++) {
        if (r->slots[i].bmp) { DeleteObject(r->slots[i].bmp); r->slots[i].bmp = NULL; }
    }
    memset(r->slots, 0, sizeof(r->slots));
    r->cache = NULL;
    r->cacheW = 0;
    r->cacheH = 0;
    r->cacheQ = -1;
    r->activeSlot = -1;
}

static int vb6_ZoomFindCache(vb6_ZoomRaster* r, int w, int h, int q,
                             int sx, int sy, int sw, int sh) {
    int i;
    for (i = 0; i < VB6_ZOOM_MAX_CACHE; i++) {
        vb6_ZoomCacheSlot* sl = &r->slots[i];
        if (sl->bmp && sl->w == w && sl->h == h && sl->q == q
            && sl->srcX == sx && sl->srcY == sy && sl->srcW == sw && sl->srcH == sh) {
            sl->lastUse = ++r->useClock;
            r->cache = sl->bmp;
            r->cacheW = w;
            r->cacheH = h;
            r->cacheQ = q;
            r->activeSlot = i;
            return 1;
        }
    }
    return 0;
}

static int vb6_ZoomPutCache(vb6_ZoomRaster* r, HBITMAP bmp, int q,
                            int sx, int sy, int sw, int sh) {
    int i, victim = 0;
    DWORD oldest = 0xFFFFFFFFu;
    for (i = 0; i < VB6_ZOOM_MAX_CACHE; i++) {
        if (!r->slots[i].bmp) { victim = i; oldest = 0; break; }
        if (r->slots[i].lastUse < oldest) { oldest = r->slots[i].lastUse; victim = i; }
    }
    if (r->slots[victim].bmp) DeleteObject(r->slots[victim].bmp);
    r->slots[victim].bmp = bmp;
    r->slots[victim].w = r->cacheW;
    r->slots[victim].h = r->cacheH;
    r->slots[victim].q = q;
    r->slots[victim].srcX = sx;
    r->slots[victim].srcY = sy;
    r->slots[victim].srcW = sw;
    r->slots[victim].srcH = sh;
    r->slots[victim].lastUse = ++r->useClock;
    r->cache = bmp;
    r->cacheQ = q;
    r->activeSlot = victim;
    return 1;
}

static int vb6_ZoomSse2Available(void) {
    static int state = -1;
    if (state < 0) {
#if defined(_M_X64) || defined(_M_AMD64)
        state = 1;
#else
        HMODULE k32 = GetModuleHandleW(L"kernel32.dll");
        BOOL (WINAPI *pf)(DWORD) = NULL;
        if (k32) pf = (BOOL (WINAPI *)(DWORD))(void*)GetProcAddress(k32, "IsProcessorFeaturePresent");
        state = (pf && pf(10 /*PF_XMMI64_INSTRUCTIONS_AVAILABLE*/)) ? 1 : 0;
#endif
        if (getenv("C3_NO_ZOOM_SSE")) state = 0;
    }
    return state;
}

static double vb6_ZoomMapCoord(int dst, int dstCount, int srcCount) {
    double c = (dst + 0.5) * ((double)srcCount / (double)dstCount) - 0.5;
    if (c < 0.0) c = 0.0;
    if (c > (double)(srcCount - 1)) c = (double)(srcCount - 1);
    return c;
}

/* Q10 separable weights: taps=2 bilinear, taps=4 Catmull-Rom (a=-0.5). */
static void vb6_ZoomMakeTaps(double coord, int count, int taps, vb6_ZoomTap* out) {
    int k;
    int base = (int)floor(coord);
    double t = coord - base;
    double t2 = t * t;
    double t3 = t2 * t;
    for (k = 0; k < taps; k++) {
        int idx;
        double w;
        if (taps == 2) {
            idx = (k == 0) ? base : (base + 1);
            w = (k == 0) ? (1.0 - t) : t;
        } else {
            idx = base + k - 1;
            if (k == 0)      w = -0.5 * t3 + t2 - 0.5 * t;
            else if (k == 1) w =  1.5 * t3 - 2.5 * t2 + 1.0;
            else if (k == 2) w = -1.5 * t3 + 2.0 * t2 + 0.5 * t;
            else             w =  0.5 * t3 - 0.5 * t2;
        }
        if (idx < 0) idx = 0;
        if (idx >= count) idx = count - 1;
        out->idx[k] = idx;
        out->w[k] = (short)(int)(w * VB6_ZOOM_WQP + (w >= 0 ? 0.5 : -0.5));
    }
}

/* Zero-dependency SSE2 separable resampler on premultiplied 32bpp BGRA.
 * Returns 0 on unsupported CPU / oversized intermediate / allocation failure. */
static int vb6_ZoomResampleSSE2(int taps, const unsigned char* srcBits,
                                int sw, int sh, int srcX, int srcY, int srcW, int srcH,
                                unsigned char* dstBits, int dw, int dh) {
    vb6_ZoomTap *xt, *yt;
    unsigned char* tmp;
    size_t tmpBytes;
    int x, y, k;
#ifdef _MSC_VER
    const __m128i zero = _mm_setzero_si128();
#endif
    if (!vb6_ZoomSse2Available() || !srcBits || !dstBits
        || dw <= 0 || dh <= 0 || srcW <= 0 || srcH <= 0
        || taps < 2 || taps > VB6_ZOOM_MAX_TAPS) return 0;
    tmpBytes = (size_t)dw * (size_t)srcH * 4;
    if (tmpBytes > 64u * 1024u * 1024u) return 0;
    xt = (vb6_ZoomTap*)malloc((size_t)dw * sizeof(*xt));
    yt = (vb6_ZoomTap*)malloc((size_t)dh * sizeof(*yt));
    tmp = (unsigned char*)malloc(tmpBytes);
    if (!xt || !yt || !tmp) { free(xt); free(yt); free(tmp); return 0; }
    for (x = 0; x < dw; x++)
        vb6_ZoomMakeTaps(vb6_ZoomMapCoord(x, dw, srcW), srcW, taps, &xt[x]);
    for (y = 0; y < dh; y++)
        vb6_ZoomMakeTaps(vb6_ZoomMapCoord(y, dh, srcH), srcH, taps, &yt[y]);

    /* Pass 1: horizontal (source sub-rect -> dw x srcH). */
    for (y = 0; y < srcH; y++) {
        const unsigned char* srow = srcBits + ((size_t)(srcY + y) * sw + srcX) * 4;
        unsigned char* trow = tmp + (size_t)y * dw * 4;
        for (x = 0; x + 4 <= dw; x += 4) {
#ifdef _MSC_VER
            __m128i accLo = _mm_setzero_si128();
            __m128i accHi = _mm_setzero_si128();
            for (k = 0; k < taps; k++) {
                __m128i p = _mm_setr_epi32(
                    *(const int*)(srow + (size_t)xt[x + 0].idx[k] * 4),
                    *(const int*)(srow + (size_t)xt[x + 1].idx[k] * 4),
                    *(const int*)(srow + (size_t)xt[x + 2].idx[k] * 4),
                    *(const int*)(srow + (size_t)xt[x + 3].idx[k] * 4));
                __m128i wLo = _mm_setr_epi16(xt[x + 0].w[k], xt[x + 0].w[k],
                                             xt[x + 0].w[k], xt[x + 0].w[k],
                                             xt[x + 1].w[k], xt[x + 1].w[k],
                                             xt[x + 1].w[k], xt[x + 1].w[k]);
                __m128i wHi = _mm_setr_epi16(xt[x + 2].w[k], xt[x + 2].w[k],
                                             xt[x + 2].w[k], xt[x + 2].w[k],
                                             xt[x + 3].w[k], xt[x + 3].w[k],
                                             xt[x + 3].w[k], xt[x + 3].w[k]);
                accLo = _mm_add_epi16(accLo, _mm_mullo_epi16(_mm_unpacklo_epi8(p, zero), wLo));
                accHi = _mm_add_epi16(accHi, _mm_mullo_epi16(_mm_unpackhi_epi8(p, zero), wHi));
            }
            _mm_storeu_si128((__m128i*)(trow + x * 4),
                _mm_packus_epi16(_mm_srai_epi16(accLo, 10), _mm_srai_epi16(accHi, 10)));
#else
            for (k = 0; k < 4; k++) trow[(x + k) * 4] = 0;
#endif
        }
        for (; x < dw; x++) {
            int c0 = 0, c1 = 0, c2 = 0, c3 = 0;
            for (k = 0; k < taps; k++) {
                const unsigned char* p = srow + (size_t)xt[x].idx[k] * 4;
                int w = xt[x].w[k];
                c0 += p[0] * w; c1 += p[1] * w;
                c2 += p[2] * w; c3 += p[3] * w;
            }
            trow[x * 4 + 0] = (unsigned char)((c0 + 512) >> 10);
            trow[x * 4 + 1] = (unsigned char)((c1 + 512) >> 10);
            trow[x * 4 + 2] = (unsigned char)((c2 + 512) >> 10);
            trow[x * 4 + 3] = (unsigned char)((c3 + 512) >> 10);
        }
    }

    /* Pass 2: vertical (dw x srcH -> dw x dh). */
    for (y = 0; y < dh; y++) {
        unsigned char* drow = dstBits + (size_t)y * dw * 4;
        for (x = 0; x + 4 <= dw; x += 4) {
#ifdef _MSC_VER
            __m128i accLo = _mm_setzero_si128();
            __m128i accHi = _mm_setzero_si128();
            for (k = 0; k < taps; k++) {
                __m128i p = _mm_loadu_si128(
                    (const __m128i*)(tmp + (size_t)yt[y].idx[k] * dw * 4 + x * 4));
                __m128i w = _mm_set1_epi16(yt[y].w[k]);
                accLo = _mm_add_epi16(accLo, _mm_mullo_epi16(_mm_unpacklo_epi8(p, zero), w));
                accHi = _mm_add_epi16(accHi, _mm_mullo_epi16(_mm_unpackhi_epi8(p, zero), w));
            }
            _mm_storeu_si128((__m128i*)(drow + x * 4),
                _mm_packus_epi16(_mm_srai_epi16(accLo, 10), _mm_srai_epi16(accHi, 10)));
#else
            for (k = 0; k < 16; k++) drow[x * 4 + k] = 0;
#endif
        }
        for (; x < dw; x++) {
            int c0 = 0, c1 = 0, c2 = 0, c3 = 0;
            for (k = 0; k < taps; k++) {
                const unsigned char* p = tmp + (size_t)yt[y].idx[k] * dw * 4 + x * 4;
                int w = yt[y].w[k];
                c0 += p[0] * w; c1 += p[1] * w;
                c2 += p[2] * w; c3 += p[3] * w;
            }
            drow[x * 4 + 0] = (unsigned char)((c0 + 512) >> 10);
            drow[x * 4 + 1] = (unsigned char)((c1 + 512) >> 10);
            drow[x * 4 + 2] = (unsigned char)((c2 + 512) >> 10);
            drow[x * 4 + 3] = (unsigned char)((c3 + 512) >> 10);
        }
    }
    free(xt); free(yt); free(tmp);
    return 1;
}

/* b999: 4x4 grid sample of the source GDI bitmap detects in-place edits to
 * the same IPicture handle without decoding the whole image each frame. */
static unsigned vb6_ZoomSampleBitmapBits(HBITMAP hbm, int w, int h) {
    HDC mem;
    HGDIOBJ old;
    unsigned hash = 2166136261u;
    int i, j;
    if (!hbm || w <= 0 || h <= 0) return 0;
    mem = CreateCompatibleDC(NULL);
    if (!mem) return 0;
    old = SelectObject(mem, hbm);
    if (old) {
        for (j = 0; j < 4; j++) {
            for (i = 0; i < 4; i++) {
                int x = (int)((long long)i * (w - 1) / 3);
                int y = (int)((long long)j * (h - 1) / 3);
                COLORREF c = GetPixel(mem, x, y);
                hash ^= (unsigned)c;
                hash *= 16777619u;
            }
        }
        SelectObject(mem, old);
    }
    DeleteDC(mem);
    return hash;
}

static int vb6_ZoomSourceSig(IPicture* pPic, void** outHandle,
                             int* outW, int* outH, unsigned* outHash) {
    OLE_HANDLE hOle = 0;
    OLE_XSIZE_HIMETRIC hmW = 0;
    OLE_YSIZE_HIMETRIC hmH = 0;
    unsigned hash = 2166136261u;
    *outHandle = NULL; *outW = 0; *outH = 0; *outHash = 0;
    if (!pPic || FAILED(pPic->lpVtbl->get_Handle(pPic, &hOle)) || !hOle) return 0;
    pPic->lpVtbl->get_Width(pPic, &hmW);
    pPic->lpVtbl->get_Height(pPic, &hmH);
    *outHandle = (void*)(UINT_PTR)hOle;
    *outW = (int)hmW;
    *outH = (int)hmH;
    hash ^= (unsigned)(UINT_PTR)hOle; hash *= 16777619u;
    hash ^= (unsigned)hmW; hash *= 16777619u;
    hash ^= (unsigned)hmH; hash *= 16777619u;
    {
        DWORD ot = GetObjectType((HGDIOBJ)(UINT_PTR)hOle);
        if (ot == OBJ_BITMAP) {
            BITMAP bm;
            memset(&bm, 0, sizeof(bm));
            if (GetObjectW((HGDIOBJ)(UINT_PTR)hOle, sizeof(bm), &bm)) {
                hash ^= vb6_ZoomSampleBitmapBits((HBITMAP)(UINT_PTR)hOle, bm.bmWidth, bm.bmHeight);
            }
        } else if (ot != OBJ_METAFILE && ot != OBJ_ENHMETAFILE) {
            ICONINFO ii;
            memset(&ii, 0, sizeof(ii));
            if (GetIconInfo((HICON)(UINT_PTR)hOle, &ii)) {
                HBITMAP hb = ii.hbmColor ? ii.hbmColor : ii.hbmMask;
                if (hb) {
                    BITMAP bm;
                    memset(&bm, 0, sizeof(bm));
                    if (GetObjectW(hb, sizeof(bm), &bm))
                        hash ^= vb6_ZoomSampleBitmapBits(hb, bm.bmWidth, bm.bmHeight);
                }
                if (ii.hbmColor) DeleteObject(ii.hbmColor);
                if (ii.hbmMask) DeleteObject(ii.hbmMask);
            }
        }
    }
    *outHash = hash;
    return 1;
}

void vb6_ZoomInvalidate(void* hwndV) {
    HWND hw = (HWND)hwndV;
    vb6_ZoomRaster* r;
    if (!hw) return;
    r = (vb6_ZoomRaster*)GetPropW(hw, L"VB6_ZoomRaster");
    if (!r) return;
    KillTimer(hw, VB6_ZOOM_TIMER_ID);
    vb6_ZoomClearCaches(r);
    if (r->master) DeleteObject(r->master);
    r->masterBits = NULL;
    free(r);
    RemovePropW(hw, L"VB6_ZoomRaster");
}

static vb6_ZoomRaster* vb6_ZoomState(HWND hw) {
    vb6_ZoomRaster* r = (vb6_ZoomRaster*)GetPropW(hw, L"VB6_ZoomRaster");
    if (!r) {
        r = (vb6_ZoomRaster*)calloc(1, sizeof(*r));
        if (!r) return NULL;
        r->cacheQ = -1;
        r->activeSlot = -1;
        if (!SetPropW(hw, L"VB6_ZoomRaster", (HANDLE)r)) { free(r); return NULL; }
        /* Optional initial scroll offset for WM_PAINT 1:1 cache blit. */
        {
            const char* sc = getenv("C3_ZOOM_SCROLL");
            if (sc && *sc) {
                r->scrollX = atoi(sc);
                const char* comma = strchr(sc, ',');
                if (comma) r->scrollY = atoi(comma + 1);
            }
        }
    }
    return r;
}

/* get_Type dispatch: decode BITMAP/ICON once into a native-size 32bpp top-down
   DIB via IPicture::Render; METAFILE is never rasterized. */
static int vb6_ZoomBuildMaster(vb6_ZoomRaster* r, IPicture* pPic, HDC refDc,
                               unsigned sigHash, void* sigHandle, int sigW, int sigH) {
    OLE_XSIZE_HIMETRIC hmW = 0;
    OLE_YSIZE_HIMETRIC hmH = 0;
    SHORT picType = 0;
    int natW = 0, natH = 0;
    void* bits = NULL;
    HBITMAP dib;
    HDC mem;
    HGDIOBJ old;
    HRESULT hr;
    if (!pPic || !refDc) return 0;
    pPic->lpVtbl->get_Type(pPic, &picType);
    if (picType != 1 /*PICTYPE_BITMAP*/ && picType != 3 /*PICTYPE_ICON*/) return 0;
    pPic->lpVtbl->get_Width(pPic, &hmW);
    pPic->lpVtbl->get_Height(pPic, &hmH);
    vb6_FPP_naturalSizeOnDc(pPic, refDc, &natW, &natH);
    if (natW <= 0 || natH <= 0) return 0;
    dib = vb6_ZoomMakeDib(natW, natH, &bits);
    if (!dib || !bits) { if (dib) DeleteObject(dib); return 0; }
    memset(bits, 0, (size_t)natW * natH * 4);
    mem = CreateCompatibleDC(refDc);
    if (!mem) { DeleteObject(dib); return 0; }
    old = SelectObject(mem, dib);
    /* HIMETRIC y up -> flipped source rect. One Render call decodes the image. */
    hr = pPic->lpVtbl->Render(pPic, mem, 0, 0, natW, natH, 0, hmH, hmW, -hmH, NULL);
    SelectObject(mem, old);
    DeleteDC(mem);
    if (FAILED(hr)) { DeleteObject(dib); return 0; }

    /* Render into BI_RGB 32bpp normally leaves alpha = 0. Treat all-zero alpha
       as opaque (same rule as vb6_DrawBitmapAlpha); premultiply partial alpha
       for AlphaBlend(AC_SRC_ALPHA). */
    {
        size_t n = (size_t)natW * natH;
        unsigned char* px = (unsigned char*)bits;
        int allZero = 1, allFF = 1, needPreMul = 0;
        for (size_t i = 0; i < n; i++) {
            unsigned char a = px[i * 4 + 3];
            if (a) allZero = 0;
            if (a != 255) allFF = 0;
            if (a < 255 && (px[i * 4] > a || px[i * 4 + 1] > a || px[i * 4 + 2] > a))
                needPreMul = 1;
        }
        if (allZero) {
            for (size_t i = 0; i < n; i++) px[i * 4 + 3] = 255;
            r->hasAlpha = 0;
        } else if (allFF) {
            r->hasAlpha = 0;
        } else {
            r->hasAlpha = 1;
            if (needPreMul) {
                for (size_t i = 0; i < n; i++) {
                    unsigned a = px[i * 4 + 3];
                    px[i * 4]     = (unsigned char)(px[i * 4] * a / 255);
                    px[i * 4 + 1] = (unsigned char)(px[i * 4 + 1] * a / 255);
                    px[i * 4 + 2] = (unsigned char)(px[i * 4 + 2] * a / 255);
                }
            }
        }
    }
    if (r->master) DeleteObject(r->master);
    r->master = dib;
    r->masterBits = bits;
    r->natW = natW;
    r->natH = natH;
    r->masterBpp = 32;
    r->srcPic = (void*)pPic;
    r->sigHash = sigHash;
    r->sigHandle = sigHandle;
    r->sigW = sigW;
    r->sigH = sigH;
    r->sigChecked = 1;
    r->redecs++;
    vb6_ZoomClearCaches(r);
    return 1;
}

/* Resample master (or its source sub-rect) into LRU-cached target-size DIB.
 * Returns 1 on LRU hit or successful build, 0 on failure. */
static int vb6_ZoomBuildCache(vb6_ZoomRaster* r, int q, HDC refDc) {
    HBITMAP dib;
    void* dstBits = NULL;
    HDC dstMem, srcMem;
    HGDIOBJ oldDst, oldSrc;
    int ok = 0;
    if (!r || !r->master || r->cacheW <= 0 || r->cacheH <= 0) return 0;
    if (vb6_ZoomFindCache(r, r->cacheW, r->cacheH, q,
                          r->srcX, r->srcY, r->srcW, r->srcH)) {
        r->lastCacheHit = 1;
        r->cacheHits++;
        r->lastSseTaps = 0;
        return 1;
    }
    r->lastCacheHit = 0;
    r->cacheMisses++;
    dib = vb6_ZoomMakeDib(r->cacheW, r->cacheH, &dstBits);
    if (!dib || !dstBits) { if (dib) DeleteObject(dib); return 0; }
    dstMem = CreateCompatibleDC(refDc);
    srcMem = CreateCompatibleDC(refDc);
    if (!dstMem || !srcMem) {
        if (dstMem) DeleteDC(dstMem);
        if (srcMem) DeleteDC(srcMem);
        DeleteObject(dib);
        return 0;
    }
    oldDst = SelectObject(dstMem, dib);
    oldSrc = SelectObject(srcMem, r->master);
    r->lastSseTaps = 0;

    if (q == VB6_ZOOM_Q_HIGH) {
        vb6_ZoomGdiPlusInit();
        if (g_vb6ZoomGdiPlus.ok) {
            void* g = NULL;
            void* img = NULL;
            if (g_vb6ZoomGdiPlus.createFromHdc(dstMem, &g) == 0 && g) {
                g_vb6ZoomGdiPlus.setInterp(g, 7);      /* HighQualityBicubic */
                g_vb6ZoomGdiPlus.setSmooth(g, 4);      /* HighQuality */
                g_vb6ZoomGdiPlus.setPixelOffset(g, 4); /* Half */
                g_vb6ZoomGdiPlus.setCompositing(g, 1); /* SourceCopy */
                if (g_vb6ZoomGdiPlus.bitmapFromHbitmap(r->master, NULL, &img) == 0 && img) {
                    /* UnitPixel = 2; bicubic resampling is pure software. */
                    if (g_vb6ZoomGdiPlus.drawRectI(g, img,
                            0, 0, r->cacheW, r->cacheH,
                            r->srcX, r->srcY, r->srcW, r->srcH,
                            2, NULL, NULL, NULL) == 0) ok = 1;
                    g_vb6ZoomGdiPlus.disposeImage(img);
                }
                g_vb6ZoomGdiPlus.deleteGraphics(g);
            }
        }
        /* b999: GDI+ unavailable -> SSE2 Catmull-Rom bicubic (quality preserved,
         * zero external dependency). Only HALFTONE if SSE2 itself is absent. */
        if (!ok && vb6_ZoomResampleSSE2(4, (const unsigned char*)r->masterBits,
                r->natW, r->natH, r->srcX, r->srcY, r->srcW, r->srcH,
                (unsigned char*)dstBits, r->cacheW, r->cacheH)) {
            ok = 1;
            r->lastSseTaps = 4;
        }
        if (!ok) q = VB6_ZOOM_Q_HALFTONE;
    }
    if (!ok && q == VB6_ZOOM_Q_FAST) {
        /* b999: SSE2 bilinear interactive preview. */
        if (vb6_ZoomResampleSSE2(2, (const unsigned char*)r->masterBits,
                r->natW, r->natH, r->srcX, r->srcY, r->srcW, r->srcH,
                (unsigned char*)dstBits, r->cacheW, r->cacheH)) {
            ok = 1;
            r->lastSseTaps = 2;
        }
    }
    if (!ok) {
        if (q == VB6_ZOOM_Q_HALFTONE) {
            SetStretchBltMode(dstMem, HALFTONE);
            SetBrushOrgEx(dstMem, 0, 0, NULL);
        } else {
            /* COLORONCOLOR fallback (nearest-neighbour / no-SSE2). */
            SetStretchBltMode(dstMem, COLORONCOLOR);
        }
        ok = StretchBlt(dstMem, 0, 0, r->cacheW, r->cacheH,
                        srcMem, r->srcX, r->srcY, r->srcW, r->srcH, SRCCOPY) ? 1 : 0;
    }
    SelectObject(dstMem, oldDst);
    SelectObject(srcMem, oldSrc);
    DeleteDC(dstMem);
    DeleteDC(srcMem);
    if (!ok) { DeleteObject(dib); return 0; }
    vb6_ZoomPutCache(r, dib, q, r->srcX, r->srcY, r->srcW, r->srcH);
    return 1;
}

static void vb6_ZoomBlitCache(vb6_ZoomRaster* r, HDC dc, int dstX, int dstY,
                              int useScroll, HDC refDc) {
    HDC mem;
    HGDIOBJ old;
    int x = dstX + (useScroll ? r->scrollX : 0);
    int y = dstY + (useScroll ? r->scrollY : 0);
    if (!r || !r->cache || !dc) return;
    mem = CreateCompatibleDC(refDc ? refDc : dc);
    if (!mem) return;
    old = SelectObject(mem, r->cache);
    if (r->hasAlpha) {
        vb6_pfnAlphaBlendT pAB = vb6_AlphaBlendProc();
        if (pAB) {
            BLENDFUNCTION bf;
            bf.BlendOp = AC_SRC_OVER;
            bf.BlendFlags = 0;
            bf.SourceConstantAlpha = 255;
            bf.AlphaFormat = AC_SRC_ALPHA;
            pAB(dc, x, y, r->cacheW, r->cacheH, mem, 0, 0, r->cacheW, r->cacheH, bf);
        } else {
            BitBlt(dc, x, y, r->cacheW, r->cacheH, mem, 0, 0, SRCCOPY);
        }
    } else {
        /* 1:1 every frame, zero scaling in WM_PAINT. */
        BitBlt(dc, x, y, r->cacheW, r->cacheH, mem, 0, 0, SRCCOPY);
    }
    SelectObject(mem, old);
    DeleteDC(mem);
}

/* Called on WM_TIMER after the 150ms quiet period to refine fast -> high. */
void vb6_ZoomRefine(void* hwndV) {
    HWND hw = (HWND)hwndV;
    vb6_ZoomRaster* r;
    HDC refDc;
    if (!hw) return;
    r = (vb6_ZoomRaster*)GetPropW(hw, L"VB6_ZoomRaster");
    if (!r || !r->pendingHigh || !r->master) return;
    r->pendingHigh = 0;
    refDc = GetDC(hw);
    if (refDc) {
        if (vb6_ZoomBuildCache(r, VB6_ZOOM_Q_HIGH, refDc)) InvalidateRect(hw, NULL, FALSE);
        ReleaseDC(hw, refDc);
    }
}

/* Main entry: returns 1 if handled by the zoom raster layer, 0 if caller must
   fall back to IPicture::Render (metafile / printer DC / non-raster type). */
int vb6_ZoomRenderPicture(void* hwndV, void* dcV, void* pPicV,
                          int dstX, int dstY, int dstW, int dstH,
                          int srcX, int srcY, int srcW, int srcH,
                          int useScroll) {
    HWND hw = (HWND)hwndV;
    HDC dc = (HDC)dcV;
    IPicture* pPic = (IPicture*)pPicV;
    SHORT picType = 0;
    vb6_ZoomRaster* r;
    HDC refDc;
    DWORD now, quiet;
    int q, changed;
    int oldSx, oldSy, oldSw, oldSh;
    if (!hw || !dc || !pPic || dstW <= 0 || dstH <= 0) return 0;
    if (getenv("C3_NO_ZOOM_LAYER")) return 0;  /* A/B diagnostic only */
    /* Printer DC exception: driver does the stretching via Render/world xform. */
    if (GetDeviceCaps(dc, TECHNOLOGY) != DT_RASDISPLAY) return 0;
    pPic->lpVtbl->get_Type(pPic, &picType);
    /* Metafile exception: never rasterize, always Render to the scaled rect. */
    if (picType != 1 /*PICTYPE_BITMAP*/ && picType != 3 /*PICTYPE_ICON*/) return 0;
    r = vb6_ZoomState(hw);
    if (!r) return 0;
    refDc = GetDC(hw);
    if (!refDc) return 0;

    /* b999: detect in-place edits to the same IPicture's underlying bitmap. */
    if (!getenv("C3_NO_ZOOM_SIG")) {
        void* hNow = NULL;
        int wNow = 0, hNow2 = 0;
        unsigned sigNow = 0;
        vb6_ZoomSourceSig(pPic, &hNow, &wNow, &hNow2, &sigNow);
        if (!r->sigChecked || r->sigHandle != hNow || r->sigW != wNow
            || r->sigH != hNow2 || r->sigHash != sigNow) {
            if (!vb6_ZoomBuildMaster(r, pPic, refDc, sigNow, hNow, wNow, hNow2)) {
                ReleaseDC(hw, refDc);
                return 0;
            }
        }
    }
    if (r->srcPic != (void*)pPic || !r->master) {
        void* hNow = NULL;
        int wNow = 0, hNow2 = 0;
        unsigned sigNow = 0;
        vb6_ZoomSourceSig(pPic, &hNow, &wNow, &hNow2, &sigNow);
        if (!vb6_ZoomBuildMaster(r, pPic, refDc, sigNow, hNow, wNow, hNow2)) {
            ReleaseDC(hw, refDc);
            return 0;
        }
    }
    oldSx = r->srcX; oldSy = r->srcY; oldSw = r->srcW; oldSh = r->srcH;
    if (srcW <= 0 || srcH <= 0) {
        r->srcX = 0; r->srcY = 0; r->srcW = r->natW; r->srcH = r->natH;
    } else {
        r->srcX = srcX; r->srcY = srcY; r->srcW = srcW; r->srcH = srcH;
    }
    if (!useScroll && dstW == r->natW && dstH == r->natH
        && srcW <= 0 && srcH <= 0) { ReleaseDC(hw, refDc); return 0; }
    r->dstW = dstW; r->dstH = dstH; r->useScroll = useScroll;
    changed = (r->cacheW != dstW || r->cacheH != dstH || r->cacheQ < 0
               || r->srcX != oldSx || r->srcY != oldSy
               || r->srcW != oldSw || r->srcH != oldSh);
    if (changed) { r->cacheW = dstW; r->cacheH = dstH; }
    now = GetTickCount();
    quiet = r->lastZoomMs ? (now - r->lastZoomMs) : (DWORD)VB6_ZOOM_REFINE_MS;
    if (changed) r->lastZoomMs = now;

    /* Exact integer 2x/3x... magnification of pixel art -> nearest neighbour. */
    if (r->srcW > 0 && r->srcH > 0
        && dstW == r->srcW * (dstW / r->srcW)
        && dstH == r->srcH * (dstH / r->srcH)
        && (dstW / r->srcW) == (dstH / r->srcH)
        && (dstW / r->srcW) >= 2) {
        q = VB6_ZOOM_Q_NEAREST;
        r->pendingHigh = 0;
    } else if (r->pendingHigh && quiet >= VB6_ZOOM_REFINE_MS) {
        q = VB6_ZOOM_Q_HIGH;
        r->pendingHigh = 0;
    } else if (changed && quiet < VB6_ZOOM_REFINE_MS) {
        q = VB6_ZOOM_Q_FAST;      /* continuous wheel zoom (SSE2 bilinear) */
        r->pendingHigh = 1;
        SetTimer(hw, VB6_ZOOM_TIMER_ID, VB6_ZOOM_REFINE_MS + 10u, NULL);
    } else {
        q = VB6_ZOOM_Q_HIGH;      /* paused / first paint: high quality */
        r->pendingHigh = 0;
    }
    r->lastCacheHit = 1;
    if (changed || q != r->cacheQ || !r->cache)
        vb6_ZoomBuildCache(r, q, refDc);
    vb6_ZoomBlitCache(r, dc, dstX, dstY, useScroll, refDc);
    if (getenv("C3_ZOOM_TRACE")) {
        int used = 0, i;
        for (i = 0; i < VB6_ZOOM_MAX_CACHE; i++)
            if (r->slots[i].bmp) used++;
        printf("[C3_ZOOM] master=%dx%d bpp=%d cache=%dx%d q=%d scroll=%d,%d ref=%d "
               "hit=%d lru=%d/%d sse=%d redec=%d\n",
               r->natW, r->natH, r->masterBpp, r->cacheW, r->cacheH, r->cacheQ,
               r->scrollX, r->scrollY, useScroll,
               r->lastCacheHit, used, VB6_ZOOM_MAX_CACHE, r->lastSseTaps, r->redecs);
        fflush(stdout);
    }
    ReleaseDC(hw, refDc);
    return 1;
}

/* Diagnostic / scroll-offset API used by fixtures. */
void   vb6_ZoomSetScroll(void* hwndV, int32_t x, int32_t y) {
    HWND hw = (HWND)hwndV;
    vb6_ZoomRaster* r;
    if (!hw) return;
    r = vb6_ZoomState(hw);
    if (!r) return;
    r->scrollX = x;
    r->scrollY = y;
    InvalidateRect(hw, NULL, FALSE);
}
int32_t vb6_ZoomQuality(void* hwndV) {
    vb6_ZoomRaster* r = (vb6_ZoomRaster*)GetPropW((HWND)hwndV, L"VB6_ZoomRaster");
    return r ? (int32_t)r->cacheQ : -1;
}
int32_t vb6_ZoomMasterWidth(void* hwndV) {
    vb6_ZoomRaster* r = (vb6_ZoomRaster*)GetPropW((HWND)hwndV, L"VB6_ZoomRaster");
    return r ? (int32_t)r->natW : 0;
}
int32_t vb6_ZoomMasterHeight(void* hwndV) {
    vb6_ZoomRaster* r = (vb6_ZoomRaster*)GetPropW((HWND)hwndV, L"VB6_ZoomRaster");
    return r ? (int32_t)r->natH : 0;
}
int32_t vb6_ZoomMasterBpp(void* hwndV) {
    vb6_ZoomRaster* r = (vb6_ZoomRaster*)GetPropW((HWND)hwndV, L"VB6_ZoomRaster");
    return r ? (int32_t)r->masterBpp : 0;
}
int32_t vb6_ZoomCacheWidth(void* hwndV) {
    vb6_ZoomRaster* r = (vb6_ZoomRaster*)GetPropW((HWND)hwndV, L"VB6_ZoomRaster");
    return r ? (int32_t)r->cacheW : 0;
}
int32_t vb6_ZoomCacheHeight(void* hwndV) {
    vb6_ZoomRaster* r = (vb6_ZoomRaster*)GetPropW((HWND)hwndV, L"VB6_ZoomRaster");
    return r ? (int32_t)r->cacheH : 0;
}

/* Shared painting for WM_PAINT and WM_PRINTCLIENT.
 * Draws the retained COM IPicture (metafile/bitmap/icon) or a raw
 * HBITMAP/HICON/HENHMETAFILE handle, honoring the Stretch property.
 * hdc is the paint DC (from BeginPaint) or the DC supplied by WM_PRINTCLIENT. */
static void vb6_ImagePaintHelper(HWND hwnd, HDC hdc) {
    RECT rc;
    GetClientRect(hwnd, &rc);

    /* Fix 187: 背景 = VB6_BackColor 属性色 (VB6 PictureBox 语义)。
     * 原先硬编码 COLOR_BTNFACE — BackColor 写入 (vb6_SetControlBackColor)
     * 后绘制路径读不到, 色块永远不变色。无属性时回落 BTNFACE (Image 默认)。
     *
     * 账 #305 第四百二十刀 (blade-425 收尾): 无显式 BackColor 时, VB6 的 Image
     * 在容器 (picTop / PictureBox) 里**跟随容器背景色**, 而不是 BTNFACE。McListBox
     * Hybrid frmListBox 顶部 Image1 蓝色徽标 (32x32 有 AND-mask 透明区) 就撞在这条:
     * 改前 helper 先 `FillRect(#F0F0F0)` 再 DrawIconEx → 图标 AND-mask 的透明区
     * 透出的是那层 BTNFACE 灰, 而 picTop 本身是白色 ⇒ 图标"带一圈灰底"。
     * 修: 无显式 BackColor 时, 拿父窗口的 BackColor 铺底 (父也没显式 → 才回落 BTNFACE)。
     * `VB6_BackColorSet` 是 vb6_SetControlBackColor 落下的显式哨兵 (未设 = NULL = 跟随父)。 */
    int stretch = (int)(INT_PTR)GetPropW(hwnd, L"VB6_Stretch");
    {
        COLORREF bg187;
        int hasOwn = (GetPropW(hwnd, L"VB6_BackColorSet") != NULL);
        if (!hasOwn) {
            HWND parent = GetParent(hwnd);
            if (parent && (GetPropW(parent, L"VB6_BackColorSet") != NULL)) {
                bg187 = vb6_ColorToColorRef(vb6_GetControlBackColor((void*)parent));
            } else {
                bg187 = vb6_ColorToColorRef(vb6_GetControlBackColor(hwnd));
            }
        } else {
            bg187 = vb6_ColorToColorRef(vb6_GetControlBackColor(hwnd));
        }
        HBRUSH hBg = CreateSolidBrush(bg187);
        FillRect(hdc, &rc, hBg);
        DeleteObject(hBg);
    }

    /* Preferred path: retained COM IPicture (from SetControlPictureFromCom).
     * Works for bitmap, icon, and metafile uniformly via IPicture::Render.
     * Fix <vbeclipse> 2026-10-06: 位图型先试 RGBA 透明绘制 (PNG/WebP 的透明区
     * 露 BackColor 而不是白底); 不透明/非位图保持原白底+Render 行为。 */
    IPicture* pPic = (IPicture*)GetPropW(hwnd, L"VB6_IPicture");
    if (pPic) {
        OLE_XSIZE_HIMETRIC hmW = 0;
        OLE_YSIZE_HIMETRIC hmH = 0;
        pPic->lpVtbl->get_Width(pPic, &hmW);
        pPic->lpVtbl->get_Height(pPic, &hmH);

        int dstW, dstH;
        if (stretch) {
            /* Stretch fills the whole client area. */
            dstW = rc.right;
            dstH = rc.bottom;
        } else {
            /* Non-stretch: draw at the picture's natural pixel size. The conversion
             * formula lives in exactly one place now (vb6_HimetricToPxOnDc, zhang 298);
             * vb6_FPP_naturalSizeOnDc 喂给它的是**这个 DC** 的 DPI, 不是屏幕的 --
             * 画到 printer/VM DC 的图片随该 DC 缩放。 */
            vb6_FPP_naturalSizeOnDc(pPic, hdc, &dstW, &dstH);
            if (dstW <= 0) dstW = rc.right;
            if (dstH <= 0) dstH = rc.bottom;
        }

        /* b998: bitmap/icon zoom+stretch on a screen DC uses the master DIB +
           resampled cache layer (WM_PAINT then BitBlt 1:1 + scroll offset).
           Metafile / printer DC / exact 1:1 fall through to legacy Render. */
        if (vb6_ZoomRenderPicture(hwnd, hdc, pPic, 0, 0, dstW, dstH,
                                  0, 0, 0, 0, 1)) return;

        /* RGBA 透明位图: 直接 AlphaBlend 到 BackColor 上 */
        OLE_HANDLE hOle206 = 0;
        SHORT nType206 = 0;
        pPic->lpVtbl->get_Type(pPic, &nType206);
        pPic->lpVtbl->get_Handle(pPic, &hOle206);
        if (nType206 == 1 /*PICTYPE_BITMAP*/ && hOle206
            && GetObjectType((HGDIOBJ)(UINT_PTR)hOle206) == OBJ_BITMAP
            && vb6_DrawBitmapAlpha(hdc, (void*)(UINT_PTR)hOle206, 0, 0, dstW, dstH)) {
            { static int s_h = 0; if (s_h < 40) { s_h++;
                 } }
            return;
        }

        /* Metafiles / QR codes typically expect a white background. */
        FillRect(hdc, &rc, (HBRUSH)GetStockObject(WHITE_BRUSH));

        /* HIMETRIC y points up, so flip the source rect: (0, hmH, hmW, -hmH). */
        HRESULT hrR = pPic->lpVtbl->Render(pPic, hdc, 0, 0, dstW, dstH,
                             0, hmH, hmW, -hmH, NULL);
        { static int s_h2 = 0; if (s_h2 < 40) { s_h2++;
             } }
        return;
    }

    HANDLE hPict = GetPropW(hwnd, L"VB6_Picture");
    int picType = (int)(INT_PTR)GetPropW(hwnd, L"VB6_PictureType");
    if (!hPict) {
        static int s_h3 = 0; if (s_h3 < 40) { s_h3++;
             }
        return;
    }

    DWORD objType = GetObjectType((HGDIOBJ)hPict);
    if (objType == OBJ_ENHMETAFILE) {
        PlayEnhMetaFile(hdc, (HENHMETAFILE)hPict, &rc);
        return;
    }
    if (objType == OBJ_BITMAP) {
        HBITMAP hBmp = (HBITMAP)hPict;
        BITMAP bm;
        GetObjectW(hBmp, sizeof(bm), &bm);
        /* Fix <vbeclipse> 2026-10-06: 32bpp 带 alpha 的先走 AlphaBlend (透明区露底色) */
        if (vb6_DrawBitmapAlpha(hdc, hBmp, 0, 0,
                                stretch ? rc.right : bm.bmWidth,
                                stretch ? rc.bottom : bm.bmHeight)) {
            return;
        }
        HDC memDC = CreateCompatibleDC(hdc);
        HBITMAP oldBmp = (HBITMAP)SelectObject(memDC, hBmp);
        if (stretch) {
            SetStretchBltMode(hdc, HALFTONE);
            SetBrushOrgEx(hdc, 0, 0, NULL);
            StretchBlt(hdc, 0, 0, rc.right, rc.bottom,
                       memDC, 0, 0, bm.bmWidth, bm.bmHeight, SRCCOPY);
        } else {
            BitBlt(hdc, 0, 0, bm.bmWidth, bm.bmHeight, memDC, 0, 0, SRCCOPY);
        }
        SelectObject(memDC, oldBmp);
        DeleteDC(memDC);
        return;
    }
    if (picType == 3) {
        DrawIconEx(hdc, 0, 0, (HICON)hPict, 0, 0, 0, NULL, DI_NORMAL);
        return;
    }
}

/* Image control subclass WndProc for WM_PAINT / WM_PRINTCLIENT rendering. */
static LRESULT CALLBACK vb6_ImageSubclassProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    if (msg == WM_PAINT) {
        // 账 #185: BeginPaint/EndPaint 归**最外层**那一趟 (生成代码里的 _Paint 臂)。
        // 上层已经把 DC 放进 VB6_PaintDC 时本层只往那张 DC 上画表面 —— 否则一次绘制
        // 出现两个 PAINTSTRUCT, 而且表面会画在用户笔画**之后**把它盖掉。
        HDC given = (HDC)(INT_PTR)GetPropW(hwnd, L"VB6_PaintDC");
        PAINTSTRUCT ps;
        HDC hdc = given;
        if (!hdc) hdc = BeginPaint(hwnd, &ps);
        if (hdc) {
            if (GetEnvironmentVariableA("C3_FORMS_TRACE", NULL, 0) > 0)
                fprintf(stderr, "[C3_F187] ImagePaint hwnd=%p bg=%06X set=%d shared=%d\r\n",
                        (void*)hwnd,
                        (unsigned)(UINT_PTR)GetPropW(hwnd, L"VB6_BackColor") & 0xFFFFFFu,
                        GetPropW(hwnd, L"VB6_BackColorSet") ? 1 : 0, given ? 1 : 0);
            // 2026-11-15 (GIF overlay 背景图): AutoRedraw 且**没有** Picture 的控件，
            // 记忆位图 (VB6_AutoRedrawDC) 就是屏幕上的唯一真相 —— 这是 VB6 的 AutoRedraw
            // 语义，也是本工程 frmUCtest Case 6 那条路的落点:
            //   TileBltRectEx Picture1.hdc, tileRect, Image1.Picture   ' 砖块写进 ARDC
            //   Picture1.Visible = True                                ' 期望上屏
            // 此前这一支**恒走** vb6_ImagePaintHelper (从 Picture 画)，没 Picture 就只
            // 填一层背景，于是 ARDC 里铺好的砖块永远不露脸 (实测: ARDC 像素 777777,
            // 屏上整片 F0F0F0)。有 Picture 的控件维持原路 — 那条路会反写 ARDC，
            // 两边一致，改了反而多一层风险。
            {
                HDC arPaint = (HDC)GetPropW(hwnd, L"VB6_AutoRedrawDC");
                /* b915: AutoRedraw 控件上屏一律以记忆位图 (ARDC) 为唯一真相 ——
                 * Picture 与用户 Line/Print/StretchBlt 都同步落入 ARDC；以前有
                 * Picture 时改走 ImagePaintHelper 从 Picture 重造画面，既抹掉覆盖
                 * 其上的绘制，又造成 vkBar 进度条逐帧白闪。无 ARDC 才走旧路。 */
                if (arPaint && arPaint != hdc) {
                    RECT rcPaint; GetClientRect(hwnd, &rcPaint);
                    BitBlt(hdc, 0, 0, rcPaint.right, rcPaint.bottom, arPaint, 0, 0, SRCCOPY);
                } else {
                    vb6_ImagePaintHelper(hwnd, hdc);
                    if (arPaint && arPaint != hdc) vb6_ImagePaintHelper(hwnd, arPaint);
                }
            }
            if (!given) EndPaint(hwnd, &ps);
        }
        return 0;
    } else if (msg == WM_PRINTCLIENT) {
        /* Printing / theming asks us to render into the provided DC. */
        HDC hdc = (HDC)wp;
        if (hdc) {
            /* 2026-11-15: 与 WM_PAINT 同口径 —— 无 Picture 的 AutoRedraw 控件从
             * 记忆位图贴 (PrintWindow/打印抓的就是这一趟; 否则截图里永远是背景色,
             * 与屏上不一致)。 */
            HDC arPrint = (HDC)GetPropW(hwnd, L"VB6_AutoRedrawDC");
            if (arPrint && arPrint != hdc) {
                RECT rcPrint; GetClientRect(hwnd, &rcPrint);
                BitBlt(hdc, 0, 0, rcPrint.right, rcPrint.bottom, arPrint, 0, 0, SRCCOPY);
            } else {
                vb6_ImagePaintHelper(hwnd, hdc);
            }
        }
        return 0;
    } else if (msg == WM_TIMER && wp == VB6_ZOOM_TIMER_ID) {
        /* b998: 150ms quiet period elapsed -> refine fast preview to high quality. */
        KillTimer(hwnd, VB6_ZOOM_TIMER_ID);
        vb6_ZoomRefine(hwnd);
        return 0;
    } else if (msg == WM_CTLCOLORSTATIC || msg == WM_CTLCOLOREDIT) {
        /* PictureBox 也是 STATIC 窗口类 ⇒ 它同时是**容器**: 放在里面的 Label/TextBox
           的 WM_CTLCOLOR* 先发给它, 不是发给窗体。此前这一臂不接, 一路转给原始
           STATIC WndProc → DefWindowProcW 的类刷 (COLOR_WINDOW = 纯白) ——
           ucTreeView 的左列 Label2 / 右列 Label1 在这种 Picture1/Picture3 容器里
           实测全是白底 (255×2805), 而 VB6 轻量 Label 默认是按钮面 240。
           口径与窗体 WndProc / sstabSubclassProc 完全一致: 统一交给
           vb6_ApplyCtlColorStatic, 由它按"显式 BackColorSet / CheckBox 默认 240"
           判定, 不适用的返回 0 再转回原 WndProc。 */
        HWND child = (HWND)lp;
        if (child) {
            LRESULT br187 = vb6_ApplyCtlColorStatic((HDC)wp, child);
            if (br187) return br187;
        }
    } else if (msg == WM_DESTROY) {
        /* Capture the original WndProc BEFORE removing props, then forward the
         * message to it. The old code removed the prop and then looked it up
         * again at the fall-through, so WM_DESTROY was lost to DefWindowProc. */
        WNDPROC origProc = (WNDPROC)GetPropW(hwnd, L"VB6_ImageOrigProc");

        /* 账 #196: `.hDC` 交出去的那张窗口 DC 归本层缓存 (VB6 是一个对象一张)，
           窗口销毁时在这里归还 —— 别在 vb6_GetControlHDC 里 ReleaseDC，那个句柄
           已经给了 VB 代码。 */
        {
            HDC hObjDC = (HDC)GetPropW(hwnd, L"VB6_ObjectDC");
            if (hObjDC) { ReleaseDC(hwnd, hObjDC); RemovePropW(hwnd, L"VB6_ObjectDC"); }
        }

        vb6_ZoomInvalidate(hwnd);
        IPicture* pPic = (IPicture*)GetPropW(hwnd, L"VB6_IPicture");
        if (pPic) {
            pPic->lpVtbl->Release(pPic);
            RemovePropW(hwnd, L"VB6_IPicture");
        }
        {   /* b915: Image 属性缓存 (FormGetImagePicture) 随窗口释放 */
            IPicture* pImgCache = (IPicture*)GetPropW(hwnd, L"VB6_ImagePictureCache");
            if (pImgCache) { RemovePropW(hwnd, L"VB6_ImagePictureCache"); pImgCache->lpVtbl->Release(pImgCache); }
            RemovePropW(hwnd, L"VB6_ImagePictureCacheBmp");
        }
        /* Fix <Command2>: 懒包出来的 IPictureDisp 缓存也在这里归还 */
        vb6_ClearPictureDisp(hwnd);
        if (origProc) {
            SetWindowLongPtrW(hwnd, GWLP_WNDPROC, (LONG_PTR)origProc);
            RemovePropW(hwnd, L"VB6_ImageOrigProc");
            return CallWindowProcW(origProc, hwnd, msg, wp, lp);
        }
        return DefWindowProcW(hwnd, msg, wp, lp);
    }
    /* Fall through to original STATIC WndProc for all other messages. */
    WNDPROC origProc = (WNDPROC)GetPropW(hwnd, L"VB6_ImageOrigProc");
    if (origProc) return CallWindowProcW(origProc, hwnd, msg, wp, lp);
    return DefWindowProcW(hwnd, msg, wp, lp);
}

void vb6_InstallImageSubclass(void* hwnd) {
    if (!hwnd) return;
    HWND hw = (HWND)hwnd;
    /* Only install once */
    if (GetPropW(hw, L"VB6_ImageOrigProc")) return;
    WNDPROC origProc = (WNDPROC)SetWindowLongPtrW(hw, GWLP_WNDPROC, (LONG_PTR)vb6_ImageSubclassProc);
    if (origProc) SetPropW(hw, L"VB6_ImageOrigProc", (HANDLE)origProc);
    if (GetEnvironmentVariableA("C3_FORMS_TRACE", NULL, 0) > 0)
        fprintf(stderr, "[C3_F187] InstallImageSubclass hwnd=%p orig=%p installed=%d\r\n",
                (void*)hw, (void*)origProc, origProc ? 1 : 0);
}

// ============================================================
// 窗体 AutoRedraw 持久表面: PaintPicture / Image / Picture (VB6 语义)
// ------------------------------------------------------------
// 账 <438>: ucSegmentedControl11_ItemClick 里 `Me.PaintPicture ...` 是窗体内建方法,
// 但宿主模型原本没有这一臂 ⇒ 每次点 Solid/Transparent 都抛 Run-time error '438',
// 后面的 `Me.Picture = Me.Image` 与 BackColorOpacity 全部没执行 (背景图不出现)。
// 这里按 VB6 语义补齐: 画进 AutoRedraw 记忆位图 -> Image 把该位图当 StdPicture 交出。
// ============================================================

/* 从 VARIANT 里取出 IPicture (VB6 传进来的是 StdPicture = IPictureDisp)。 */
static IPicture* vb6_FPP_picFromVar(const vb6_VARIANT* v) {
    IUnknown* pUnk;
    IPicture* pPic = NULL;
    if (!v) return NULL;
    if (v->vt != vb6_vtDispatch) return NULL;
    pUnk = (IUnknown*)v->pdispVal;
    if (!pUnk) return NULL;
    if (FAILED(pUnk->lpVtbl->QueryInterface(pUnk, &IID_IPicture, (void**)&pPic))) return NULL;
    return pPic;
}

/* VARIANT -> Long (PaintPicture 的坐标参数)。转问权威转换表 vb6_VariantToLong
 * (variant_i8_coverage 的 must 名单, I8/Decimal/Date 都答), 不再本地抄一张漏档的分档表。 */
static int32_t vb6_FPP_varLong(const vb6_VARIANT* v) {
    if (!v) return 0;
    return vb6_VariantToLong(*(vb6_VARIANT*)v);
}

/* Twip (1440/英寸) -> 目标 DC 上的像素; 用 DC 的 DPI 才能和 vb6 缩放口径一致。 */
static int vb6_FPP_userToPxOnDc(int32_t v, int32_t mode, int vertical) {
    if (mode <= 0) mode = 1;
    return vb6_ScaleUserToPx((double)v, mode, vertical);
}

/* 把 IPicture 按 (x,y,w,h) 渲染到 dc; 宽度/高度为 0 时用图片自然尺寸。 */
static void vb6_FPP_render(HWND hw, IPicture* pPic, HDC dc, int x, int y, int w, int h) {
    OLE_XSIZE_HIMETRIC hmW = 0;
    OLE_YSIZE_HIMETRIC hmH = 0;
    int natW = 0, natH = 0;
    pPic->lpVtbl->get_Width(pPic, &hmW);
    pPic->lpVtbl->get_Height(pPic, &hmH);
    vb6_FPP_naturalSizeOnDc(pPic, dc, &natW, &natH);
    if (w <= 0) w = natW;
    if (h <= 0) h = natH;
    if (w <= 0 || h <= 0) return;
    /* b998: scaled bitmap/icon on a screen DC -> master DIB + resampled cache
       (useScroll=0: exact 1:1 falls back to Render, printer DC / metafile too). */
    if (vb6_ZoomRenderPicture(hw, dc, pPic, x, y, w, h, 0, 0, 0, 0, 0)) return;
    /* HIMETRIC 的 y 向上, 源矩形要翻转: (0, hmH, hmW, -hmH)。 */
    pPic->lpVtbl->Render(pPic, dc, x, y, w, h, 0, hmH, hmW, -hmH, NULL);
}

void vb6_FormSetAutoRedraw(void* hwnd, int32_t val) {
    if (!hwnd) return;
    vb6_SetAutoRedraw(hwnd, val);
    if (getenv("C3_FPP_TRACE")) {
        fprintf(stderr, "[FPP] SetAutoRedraw hwnd=%p val=%d ardc=%p\n", hwnd,
                (int)val, (void*)GetPropW((HWND)hwnd, L"VB6_AutoRedrawDC"));
        fflush(stderr);
    }
    InvalidateRect((HWND)hwnd, NULL, TRUE);
}

void vb6_FormPaintPictureAt(void* hwnd, int argc, void** argv) {
    HWND hw = (HWND)hwnd;
    IPicture* pPic;
    HDC dc;
    int ownDc = 0;
    int x, y, w, h;
    int32_t scaleMode;
    vb6_UCRec* uc = NULL;
    int inUcPaint = 0;
    if (!hw || argc < 1 || !argv) return;
    pPic = vb6_FPP_picFromVar((const vb6_VARIANT*)argv[0]);
    if (getenv("C3_FPP_TRACE")) {
        fprintf(stderr, "[FPP] PaintPicture argc=%d pic=%p argv0=%p vt=%d\n",
                (int)argc, (void*)pPic, argv[0],
                argv[0] ? ((const vb6_VARIANT*)argv[0])->vt : -1);
        fflush(stderr);
    }
    if (!pPic) return;
    /* UserControl 的 AutoRedraw 记忆位图挂在实例记录 (r->adSurf) 上，不在
       VB6_AutoRedrawDC 窗口属性里。MyButton.Refresh 正是在 Paint 内调
       PaintPicture：旧实现退到窗口 DC 绘制、随后又被 adSurf 的 BitBlt 盖掉，
       图标因此永远不可见；末尾的 InvalidateRect 还把 WM_PAINT 排成死循环。 */
    uc = vb6_uc_findByHwnd(hw);
    if (uc) {
        inUcPaint = (uc->hdc != NULL);
        dc = vb6_uc_autoRedrawDC(uc);
        if (!dc && inUcPaint) dc = uc->hdc;
    } else {
        dc = (HDC)GetPropW(hw, L"VB6_AutoRedrawDC");
    }
    if (!dc) { dc = GetDC(hw); ownDc = 1; }
    /* 坐标单位 = 该窗口自己的 ScaleMode (MyButton .ctl 声明 ScaleMode=3 Pixel;
       旧实现一律按缇折 15 倍，16x16 图标被缩成 1 像素)。 */
    scaleMode = vb6_WindowScaleModeSelf(hw);
    x = (argc > 1) ? vb6_FPP_userToPxOnDc(vb6_FPP_varLong((const vb6_VARIANT*)argv[1]), scaleMode, 0) : 0;
    y = (argc > 2) ? vb6_FPP_userToPxOnDc(vb6_FPP_varLong((const vb6_VARIANT*)argv[2]), scaleMode, 1) : 0;
    w = (argc > 3) ? vb6_FPP_userToPxOnDc(vb6_FPP_varLong((const vb6_VARIANT*)argv[3]), scaleMode, 0) : 0;
    h = (argc > 4) ? vb6_FPP_userToPxOnDc(vb6_FPP_varLong((const vb6_VARIANT*)argv[4]), scaleMode, 1) : 0;
    if (getenv("C3_FPP_TRACE")) {
        fprintf(stderr, "[FPP] PaintPicture dc=%p own=%d mode=%d x=%d y=%d w=%d h=%d argc=%d a3=%d a4=%d\n",
                (void*)dc, ownDc, (int)scaleMode, x, y, w, h, (int)argc,
                argc > 3 ? vb6_FPP_varLong((const vb6_VARIANT*)argv[3]) : 0,
                argc > 4 ? vb6_FPP_varLong((const vb6_VARIANT*)argv[4]) : 0);
        fflush(stderr);
    }
    vb6_FPP_render(hw, pPic, dc, x, y, w, h);
    if (ownDc) ReleaseDC(hw, dc);
    /* Paint 期间不能自己再排 WM_PAINT；AutoRedraw 表面会在当前这帧末尾被
       uc_host_window.c BitBlt 上屏，外部调用才需要 InvalidateRect 触发重绘。 */
    if (!inUcPaint) InvalidateRect(hw, NULL, TRUE);
}

/* UserControl.PaintPicture: SnowCalcButton 的 9 宫格皮肤在 UserControl 的 Paint 里
   逐片画到 UserControl.hDC。坐标参数单位是 UserControl.ScaleMode (默认缇),
   来源/目标都按 DC 的 DPI 折算成像素; 源矩形按 HIMETRIC (y 向上) 翻转后交给
   IPicture::Render。 */
void vb6_UserControl_PaintPicture(void* picture, float destX, float destY,
                                  float destW, float destH, float srcX,
                                  float srcY, float srcW, float srcH, ...) {
    extern void* vb6_UserControl_hDC;
    extern void* vb6_UserControl_hWnd;
    IUnknown* unk;
    IPicture* pPic = NULL;
    HDC dc;
    int ownDc = 0;
    OLE_XSIZE_HIMETRIC hmW = 0;
    OLE_YSIZE_HIMETRIC hmH = 0;
    int dpiX, dpiY, x, y, w, h;
    double sxHm, syHm, swHm, shHm;

    if (!picture) return;
    unk = (IUnknown*)picture;
    if (FAILED(unk->lpVtbl->QueryInterface(unk, &IID_IPicture, (void**)&pPic)) || !pPic)
        return;
    dc = (HDC)vb6_UserControl_hDC;
    if (!dc) {
        HWND hw = (HWND)vb6_UserControl_hWnd;
        if (!hw) { pPic->lpVtbl->Release(pPic); return; }
        dc = GetDC(hw);
        ownDc = 1;
    }
    pPic->lpVtbl->get_Width(pPic, &hmW);
    pPic->lpVtbl->get_Height(pPic, &hmH);
    dpiX = GetDeviceCaps(dc, LOGPIXELSX); if (dpiX <= 0) dpiX = 96;
    dpiY = GetDeviceCaps(dc, LOGPIXELSY); if (dpiY <= 0) dpiY = 96;
    x = (int)(destX * (float)dpiX / 1440.0f + 0.5f);
    y = (int)(destY * (float)dpiY / 1440.0f + 0.5f);
    w = (int)(destW * (float)dpiX / 1440.0f + 0.5f);
    h = (int)(destH * (float)dpiY / 1440.0f + 0.5f);
    if (w <= 0 || h <= 0) {
        if (ownDc) ReleaseDC((HWND)vb6_UserControl_hWnd, dc);
        pPic->lpVtbl->Release(pPic);
        return;
    }
    /* 源坐标同为缇 (ScaleMode=1), 单位折算统一转调 vb6forms.c 的缇↔HIMETRIC 权威。 */
    swHm = (double)vb6_TwipsToHimetric((long)srcW);
    shHm = (double)vb6_TwipsToHimetric((long)srcH);
    if (swHm <= 0) swHm = hmW;
    if (shHm <= 0) shHm = hmH;
    if (srcX != 0.0f || srcY != 0.0f || srcW != 0.0f || srcH != 0.0f) {
        sxHm = (double)vb6_TwipsToHimetric((long)srcX);
        syHm = hmH - (double)vb6_TwipsToHimetric((long)srcY);   /* HIMETRIC y 向上: 顶边 y = hmH - top */
    } else {
        sxHm = 0;
        syHm = hmH;
    }
    pPic->lpVtbl->Render(pPic, dc, x, y, w, h,
                         (OLE_XPOS_HIMETRIC)(int)sxHm,
                         (OLE_YPOS_HIMETRIC)(int)syHm,
                         (OLE_XSIZE_HIMETRIC)(int)swHm,
                         (OLE_YSIZE_HIMETRIC)(-(int)shHm), NULL);
    if (ownDc) ReleaseDC((HWND)vb6_UserControl_hWnd, dc);
    pPic->lpVtbl->Release(pPic);
}

/* Form.Picture = <StdPicture> / Nothing —— VB6 把它作为背景图铺在 (0,0) 原尺寸;
   AutoRedraw=True 时实际落在记忆位图上, 所以这里同步画进 AutoRedraw DC。 */
void vb6_FormSetPictureProp(void* hwnd, const void* variant) {
    HWND hw = (HWND)hwnd;
    IPicture* pPic;
    HDC dc;
    if (!hw) return;
    pPic = vb6_FPP_picFromVar((const vb6_VARIANT*)variant);
    if (getenv("C3_FPP_TRACE")) {
        fprintf(stderr, "[FPP] SetPicture enter hw=%p pic=%p\n", hw, (void*)pPic);
        fflush(stderr);
    }
    /* 用控件那套 Picture 存储 + 失效 (属性读回、Picture=Nothing 的清理都走它)。 */
    vb6_SetControlPictureFromCom(hwnd, pPic ? (void*)pPic : NULL);
    if (getenv("C3_FPP_TRACE")) {
        fprintf(stderr, "[FPP] SetPicture stored\n");
        fflush(stderr);
    }
    dc = (HDC)GetPropW(hw, L"VB6_AutoRedrawDC");
    if (dc) {
        RECT rc;
        GetClientRect(hw, &rc);
        if (pPic) {
            vb6_FPP_render(hw, pPic, dc, 0, 0, 0, 0);
        } else {
            /* Picture=Nothing: 记忆位图回到 BackColor, 与窗体一起清空。 */
            COLORREF bg = vb6_ColorToColorRef(vb6_GetControlBackColor(hw));
            HBRUSH br;
            br = CreateSolidBrush(bg);
            FillRect(dc, &rc, br);
            DeleteObject(br);
        }
    }
    if (pPic) pPic->lpVtbl->Release(pPic);
    InvalidateRect(hw, NULL, TRUE);
    if (getenv("C3_FPP_TRACE")) {
        fprintf(stderr, "[FPP] SetPicture done\n");
        fflush(stderr);
    }
}

/* 账 (b750): 窗体 Icon / MouseIcon 写侧**真落地** —— b748 曾只显式收下不接（为不伪造）。
 * PD 运行期对这两枚只赋 Nothing（Interface.bas:1624/1628 `dstForm.MouseIcon/Icon = Nothing`，
 * 尤其给非 FormMain 的 MDI 子窗清空图标）；Nothing → vb6_FPP_picFromVar 返回 NULL → 清图标/
 * 清自定义光标，与 VB6 语义一致。若真传 IPicture（picType=icon）则取其 Handle 当 HICON。所有权
 * 严格照 vb6_FormSetPictureProp 那对（QueryInterface 得到的**临时**引用、末尾 Release，见 L906）：
 * 本函数不拥有 HICON（源 StdPicture 由 VB 引用链保活），故 Nothing 分支零生命周期风险。 */
extern void vb6_SetMouseIcon(void* hwnd, void* hCursor);

void vb6_FormSetIconProp(void* hwnd, const void* variant) {
    HWND hw = (HWND)hwnd;
    IPicture* p;
    HICON hi = NULL;
    if (!hw) return;
    p = vb6_FPP_picFromVar((const vb6_VARIANT*)variant);   /* Nothing/Empty → NULL */
    if (p) {
        OLE_HANDLE hh = 0;
        if (SUCCEEDED(p->lpVtbl->get_Handle(p, &hh))) hi = (HICON)(UINT_PTR)hh;
    }
    /* VB6 Form.Icon 同时驱动标题栏小图与任务栏大图；两档都写。NULL = 回落类默认图标。 */
    SendMessageW(hw, WM_SETICON, ICON_SMALL, (LPARAM)hi);
    SendMessageW(hw, WM_SETICON, ICON_BIG,   (LPARAM)hi);
    if (p) p->lpVtbl->Release(p);
}

void vb6_FormSetMouseIconProp(void* hwnd, const void* variant) {
    HWND hw = (HWND)hwnd;
    IPicture* p;
    HCURSOR hc = NULL;
    if (!hw) return;
    p = vb6_FPP_picFromVar((const vb6_VARIANT*)variant);
    if (p) {
        OLE_HANDLE hh = 0;
        if (SUCCEEDED(p->lpVtbl->get_Handle(p, &hh)) && hh) {
            HICON hi = (HICON)(UINT_PTR)hh;
            /* MouseIcon = 拿图标当光标：从 HICON 拷一枚**独立** HCURSOR 交光标层，避免把归
             * StdPicture 所有的 HICON 直接塞进 GCLP_HCURSOR（源图释放后即悬垂）。 */
            hc = (HCURSOR)CopyImage(hi, IMAGE_ICON, GetSystemMetrics(SM_CXCURSOR),
                                    GetSystemMetrics(SM_CYCURSOR), 0);
        }
        p->lpVtbl->Release(p);
    }
    vb6_SetMouseIcon((void*)hw, hc);   /* Nothing → NULL → 清自定义光标 */
}

/* Form.Image 读出 AutoRedraw 位图的 StdPicture (fOwn=FALSE: 位图归窗体缓存)。 */
void* vb6_FormGetImagePicture(void* hwnd) {
    HWND hw = (HWND)hwnd;
    HBITMAP hbm;
    PICTDESC pd;
    IPicture* pPic = NULL;
    if (!hw) return NULL;
    hbm = (HBITMAP)GetPropW(hw, L"VB6_AutoRedrawBmp");
    if (getenv("C3_FPP_TRACE")) {
        fprintf(stderr, "[FPP] GetImage hw=%p bmp=%p\n", hw, (void*)hbm);
        fflush(stderr);
    }
    if (!hbm) {
        IPicture* old = (IPicture*)GetPropW(hw, L"VB6_ImagePictureCache");
        if (old) { RemovePropW(hw, L"VB6_ImagePictureCache"); old->lpVtbl->Release(old); }
        RemovePropW(hw, L"VB6_ImagePictureCacheBmp");
        return NULL;
    }
    /* b915: 每窗口缓存一枚 IPicture 并登记进 Picture 注册表 ——
     * 以前每次都新建且不登记，`pct.Picture = tpn.Image` 把 IPicture* 当裸
     * HBITMAP 喂给 STATIC / ImagePaintHelper，逐帧白闪。缓存让返回指针可借
     * 给 SetControlPictureFromCom (由它 AddRef) 且不再每 tick 泄漏对象。 */
    {   IPicture* cached = (IPicture*)GetPropW(hw, L"VB6_ImagePictureCache");
        HBITMAP cachedBmp = (HBITMAP)GetPropW(hw, L"VB6_ImagePictureCacheBmp");
        if (cached && cachedBmp == hbm) return (void*)cached;
        if (cached) {
            RemovePropW(hw, L"VB6_ImagePictureCache");
            cached->lpVtbl->Release(cached);
        }
        RemovePropW(hw, L"VB6_ImagePictureCacheBmp");
    }
    ZeroMemory(&pd, sizeof(pd));
    pd.cbSizeofstruct = sizeof(pd);
    pd.picType = PICTYPE_BITMAP;
    pd.bmp.hbitmap = hbm;
    pd.bmp.hpal = NULL;
    if (FAILED(OleCreatePictureIndirect(&pd, &IID_IPicture, FALSE, (void**)&pPic))) return NULL;
    vb6_PictureRegister((void*)pPic);
    SetPropW(hw, L"VB6_ImagePictureCache", (HANDLE)pPic);
    SetPropW(hw, L"VB6_ImagePictureCacheBmp", (HANDLE)hbm);
    return (void*)pPic;
}

/* b915: SetAutoRedraw 建好 ARDC 后把已存在的 Picture 镜进去 —— 否则
 * AutoRedraw 控件 WM_PAINT 以 ARDC 为唯一真相时，先设 Picture 后开
 * AutoRedraw 的控件会丢图。 */
void vb6_AutoRedrawMirrorExisting(void* hwnd) {
    HWND hw = (HWND)hwnd;
    if (!hw) return;
    if (GetPropW(hw, L"VB6_IPicture") || GetPropW(hw, L"VB6_Picture"))
        vb6_MirrorPictureToAutoRedraw(hw);
}

