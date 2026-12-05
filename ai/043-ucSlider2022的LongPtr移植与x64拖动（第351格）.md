# 043 — ucSlider_2022 的 LongPtr 移植：x64 首次与 x86 同源启动并拖动（第 351 格）

日期：2026-12-02

## 一句话结论

`tests/ucSlider_2022` 从「x86 能跑、x64 两处必崩」变成**同一份源码 x86/x64 都能启动 + 拖动滑块**，
判据是同一份像素脚本 `tests/guisample/ucslider_px.ps1` 的双档读数与真 VB6 对齐；
VB6 侧用 `#If VBA7 = 0` 的 `Enum LongPtr` 垫片保住「这段代码在真 VB6 里仍然编得过」。

## 修前 x64 的两道崩

两道都是「指针塞进 32 位 Long」，但崩法不同，必须分开取证：

| # | 崩点 | 症状 | 取证 |
|---|---|---|---|
| 1 | `modIOleInPlaceActiveObject.InitIPAO` 的 `m_IPAO = VarPtr(m_IOleInPlaceActiveObject)` | `exit=6`，`Unhandled VB6 Error #6: Overflow` | map 回查：`vb6_form_create_Form1 → ucSlider_ucHostInit → UserControl_Initialize → InitIPAO +0x187`，溢出点 `vb6_ChkLong` |
| 2 | `GdipImageRotateFlip hImgKnob`（`UserControl_ReadProperties`） | `exit=0xC000041D`，stderr 无输出 | `C3_CRASH_TRACE=1`：`AV write target=0xffffffffe00a1f0c`，调用链 `ReadProperties → vb6_lw_GdipImageRotateFlip → vb6_di_GdipImageRotateFlip` |

第 2 类是**指针被截断成 32 位后又被符号扩展**，目标地址形如 `0xffffffffe00a1f0c`、`0xffffffffddca8a30`
—— 见到这个形状基本可以直接判定「某处 `As Long` 装了 GDI+/GDI 句柄」。

## 移植口径（可复用）

1. **装指针/句柄/函数地址 → `LongPtr`**；计数 / HRESULT / 位域 / 尺寸 → 保持 `Long`。
   GDI+ 的 `Gp*` 一族（Graphics/Image/Brush/Pen/Path/Font/FontFamily/StringFormat/ImageAttributes/
   Effect）全是句柄；`GdipXxx` 的 `As Long` 返回值是 Status，**不要**改成 LongPtr。
2. **与 Win32 对齐的结构体字段必须同步改宽**：`MSG.hwnd/wParam/lParam`、
   `OLEINPLACEFRAMEINFO.hwndFrame/haccel`、`GdiplusStartupInput.DebugEventCallback`、
   `PicBmp.hBmp/hPal`。少改一个字段，后面的字段整体错位（`GdiplusStartup` 尤其致命）。
3. **vtable 偏移按运行时指针宽度算**：`VtblOff(idx) = idx * LenB(p)`，不要写死 `*4`
   （`LenB(LongPtr)` 实测 x64=8 / x86=4；写死 `*4` 时崩溃码是 `0xC000041D`）。
4. **用户函数返回句柄也要改**：`RoundRectangle(...) As Long`、`CreateBrushTexture(...) As Long`
   这类「返回 `mPath`/`hBrush`」的函数，只改局部变量不够，返回值一次截断就够崩。
5. **同一条 `Dim` 里的多变量**（`Dim hGraphics As Long, hPen As Long`）最容易漏 —— 逐行的
   `Dim x As Long` 正则抓不到它。
6. **形参名不一定带 `h` 前缀**：`GdipAddPathString(..., ByVal mString As Long, ...)`（LPCWSTR）、
   `GdipCreateFontFamilyFromName(ByVal Name As Long, ByVal fontCollection As Long, ...)`
   —— 名字是 `mString`/`Name`/`fontCollection`/`mFamily`，按「名字白名单」扫会漏，要按
   「这个位置装的是什么」复核。

## VB6 兼容：`Enum LongPtr` 垫片

VB6 没有 `LongPtr`（只有 32 位 `Long`）。用户给的办法是拿「32 位 Enum 可以当声明类型」顶上：

```vb
#If VBA7 = 0 Then
Enum LongPtr
    [_]
End Enum
#End If
```

- 真 VB6：`VBA7` 未定义 ⇒ `0` ⇒ 枚举生效，`As LongPtr` 就是 32 位，与被改之前逐字节等价；
- VBA7 / C3：`VBA7` 预定义为 `True`（`src/preprocessor/preprocessor.cpp` 的 `constants_["vba7"]`）
  ⇒ 整块被预处理掉，走内建指针宽度类型。

于是**同一份夹具**在真 VB6 与 C3 两边都编得过，不需要维护两份源码。

## 一处无法移植的东西：`clsSubClass` 的 32 位自造 thunk

`clsSubClass.cls`（Paul Caton 的 self-subclass）把一串 **32 位机器码**
（`push ebp` / `mov ebx,imm32` / `call [ebx+off]` …）写进 `VirtualAlloc` 的可执行页，
再把 thunk 地址交给 `SetWindowLong(GWL_WNDPROC)`，并在 `zAddressOf` 里按 32 位 vtable 布局
扫方法地址。这在 x64 上没有对应物：机器码本身、栈帧、vtable 项宽全是 32 位的，
改 `LongPtr` 只会把「写错」变成「写得更大」。

处置：`Form1.Form_Load` 里用 `#If Win64 = 0` 包住子类化三行 —— VB6（`Win64` 未定义 = 0）
走原路，C3 x64 跳过，代价只是 Form/Picture1 的滚轮转发。要真正在 x64 上恢复滚轮，
得另写一条 `AddressOf` + `SetWindowLongPtr` 的模块级 WndProc 通道（本轮不做，记在这里）。

## 判据（x86 / x64 同一套，读数对上真 VB6）

```
ucslider cw=1020x539 scale=1.25 A1.bg=0.899 A2.knobPngBlue≈1135-1137 B.slider4PureBlack=0
         D.dragGreen=1781->1781 top=256 PASS
```

- x86：`1135 / 1781 / 256` —— 与基准逐字相同；
- x64：`1137 / 1781 / 256` —— 只差 2 枚抗锯齿像素。

`tests/run_tests.ps1` 新增 `ucSlider_2022_x64` 一条（`-Arch x64` + 同一像素脚本），
把「x64 一拖动就自动消失」这个回归钉住；修前它在 D 档（拖动）必红：
`CRASH exit=0xC000041D (双击等价启动后 20s 内进程自己退出)`。

## 排查手法留档

- `C3_CRASH_TRACE=1` 会装未处理异常过滤器并打印 `[C3_CRASH] code=… av … target=… #n rva=…`
  （`src/rtl/core/vb6rtl/vb6rtl.c`），比在 VB 侧撒 `Debug.Print` 探针精确得多；
- rva → 符号：用 `--output-dir` 里那份 `.map`，行格式
  ` 0001:0002c9a0  name  000000014002d9a0 f   Form1.obj`，**RVA = 段 0001 偏移 + 0x1000**；
- `0xC000041D`（STATUS_FATAL_USER_CALLBACK_EXCEPTION）+ stderr 干净 = 某个窗口过程里发生了
  访问违例，别在 VB 侧找 `On Error`，直接看 `C3_CRASH_TRACE`。