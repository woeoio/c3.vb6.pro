VERSION 5.00
Begin VB.UserControl Uc790 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
End
Attribute VB_Name = "Uc790"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' 账 #305 第374刀 (ComCtlsDemo StatusBar 面板图标) 的回归锁。
'
' 靶 = 一枚**真的** VB6 StdPicture 流: XF790.frx 里那 1564 字节是从 ComCtlsDemo 的
' MainForm.frx **原样搬过来**的 InitPanels PropertyBag (第 1 个面板的 Picture 就是
' 16x16/4bpp + 1bpp AND 掩码的图标数据)。整条链与 StatusBar 面板完全同形:
'   PropBag.Contents = <内层 bag 字节>  ->  vb6_bag_deserialize
'   ReadProperty("InitPanelsPicture1")  ->  VT_DISPATCH -> vb6_bag_make_picture
'
' 判据三面 (旧实现三面全错):
'   1) PicType      —— 必须是 3 (vbPicTypeIcon)。旧实现自己搓 24bpp DIB 包成
'                      PICTYPE_BITMAP ⇒ 答 1, 于是 Common.bas 的 RenderPicture 走
'                      .Render (StretchBlt) 而不是 DrawIconEx, 掩码根本不参与。
'   2) IconToImageList —— comctl32 必须收下这枚句柄 (清单里 1 张)。这条是 371 那次
'                      "图标全线丢" 的复现位。
'   3) TransparentPixels —— 洋红底上 DrawIconEx 一次, 数**还是洋红**的像素。
'                      0 < n < 256 才是真透明 (掩码生效); 旧实现把掩码烘成
'                      &HC0C0C0 银灰, 图标里没有透明格, 且类型是 1 时这枚句柄
'                      压根不是 HICON ⇒ 一枚也画不出来 (n = 256)。
'
' ⚠ Declare 必须写在本 .ctl 里: 跨模块的 Private Declare 看不见, 而**看不见原型**时
' 发码就是隐式 int —— ImageList_Create 返回的 HIMAGELIST 被截成 32 位, 后面
' ImageList_ReplaceIcon 一律返 -1 (本夹具第一版就栽在这; 语料 ImageList.ctl 也是每个
' 模块各写一份 Declare, 同一口径)。
#If VBA7 Then
Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hWnd As LongPtr, ByVal hDC As LongPtr) As Long
Private Declare PtrSafe Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As LongPtr) As LongPtr
Private Declare PtrSafe Function CreateCompatibleBitmap Lib "gdi32" (ByVal hDC As LongPtr, ByVal nWidth As Long, ByVal nHeight As Long) As LongPtr
Private Declare PtrSafe Function CreateSolidBrush Lib "gdi32" (ByVal crColor As Long) As LongPtr
Private Declare PtrSafe Function SelectObject Lib "gdi32" (ByVal hDC As LongPtr, ByVal hObject As LongPtr) As LongPtr
Private Declare PtrSafe Function DeleteObject Lib "gdi32" (ByVal hObject As LongPtr) As Long
Private Declare PtrSafe Function DeleteDC Lib "gdi32" (ByVal hDC As LongPtr) As Long
Private Declare PtrSafe Function PatBlt Lib "gdi32" (ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal dwRop As Long) As Long
Private Declare PtrSafe Function GetPixel Lib "gdi32" (ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long) As Long
Private Declare PtrSafe Function DrawIconEx Lib "user32" (ByVal hDC As LongPtr, ByVal XLeft As Long, ByVal YTop As Long, ByVal hIcon As LongPtr, ByVal CXWidth As Long, ByVal CYWidth As Long, ByVal istepIfAniCur As Long, ByVal hbrFlickerFreeDraw As LongPtr, ByVal diFlags As Long) As Long
Private Declare PtrSafe Function ImageList_Create Lib "comctl32" (ByVal cx As Long, ByVal cy As Long, ByVal flags As Long, ByVal cInitial As Long, ByVal cGrow As Long) As LongPtr
Private Declare PtrSafe Function ImageList_ReplaceIcon Lib "comctl32" (ByVal himl As LongPtr, ByVal i As Long, ByVal hIcon As LongPtr) As Long
Private Declare PtrSafe Function ImageList_GetImageCount Lib "comctl32" (ByVal himl As LongPtr) As Long
Private Declare PtrSafe Function ImageList_Destroy Lib "comctl32" (ByVal himl As LongPtr) As Long
#Else
Private Declare Function GetDC Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hWnd As Long, ByVal hDC As Long) As Long
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hDC As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long
Private Declare Function CreateSolidBrush Lib "gdi32" (ByVal crColor As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hDC As Long, ByVal hObject As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function PatBlt Lib "gdi32" (ByVal hDC As Long, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal dwRop As Long) As Long
Private Declare Function GetPixel Lib "gdi32" (ByVal hDC As Long, ByVal x As Long, ByVal y As Long) As Long
Private Declare Function DrawIconEx Lib "user32" (ByVal hDC As Long, ByVal XLeft As Long, ByVal YTop As Long, ByVal hIcon As Long, ByVal CXWidth As Long, ByVal CYWidth As Long, ByVal istepIfAniCur As Long, ByVal hbrFlickerFreeDraw As Long, ByVal diFlags As Long) As Long
Private Declare Function ImageList_Create Lib "comctl32" (ByVal cx As Long, ByVal cy As Long, ByVal flags As Long, ByVal cInitial As Long, ByVal cGrow As Long) As Long
Private Declare Function ImageList_ReplaceIcon Lib "comctl32" (ByVal himl As Long, ByVal i As Long, ByVal hIcon As Long) As Long
Private Declare Function ImageList_GetImageCount Lib "comctl32" (ByVal himl As Long) As Long
Private Declare Function ImageList_Destroy Lib "comctl32" (ByVal himl As Long) As Long
#End If

Private mPic As IPictureDisp

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    Dim b As Variant
    b = PropBag.ReadProperty("PicBag", 0)
    If IsEmpty(b) Then Exit Sub
    PropBag.Contents = b
    Set mPic = PropBag.ReadProperty("InitPanelsPicture1", Nothing)
End Sub

Public Function PicType() As Long
    If mPic Is Nothing Then
        PicType = -1
    Else
        PicType = mPic.Type
    End If
End Function

Public Function PicHandleNonZero() As Long
    If mPic Is Nothing Then
        PicHandleNonZero = 0
    ElseIf mPic.Handle <> 0 Then
        PicHandleNonZero = -1
    Else
        PicHandleNonZero = 0
    End If
End Function

' 把图标塞进 ImageList; 交回清单里的张数 (1 = comctl32 收下了这枚 HICON)
Public Function IconToImageList() As Long
    Dim himl As LongPtr, hIcon As LongPtr
    Const ILC_COLOR24 As Long = &H18
    Const ILC_MASK As Long = &H1
    IconToImageList = -2
    If mPic Is Nothing Then Exit Function
    himl = ImageList_Create(16, 16, (ILC_COLOR24 Or ILC_MASK), 1, 4)
    If himl = 0 Then Exit Function
    hIcon = mPic.Handle
    ImageList_ReplaceIcon himl, -1, hIcon
    IconToImageList = ImageList_GetImageCount(himl)
    ImageList_Destroy himl
End Function

' 洋红底上画一次, 数还是洋红的像素: 0 < n < 256 = 掩码生效
Public Function TransparentPixels() As Long
    Dim hdcS As LongPtr, hdcM As LongPtr, hbm As LongPtr, hbmOld As LongPtr
    Dim hbr As LongPtr, hbrOld As LongPtr, hIcon As LongPtr
    Dim x As Long, y As Long, n As Long
    Const PATCOPY As Long = &HF00021
    Const DI_NORMAL As Long = &H3
    If mPic Is Nothing Then
        TransparentPixels = -1
        Exit Function
    End If
    hIcon = mPic.Handle
    hdcS = GetDC(0)
    hdcM = CreateCompatibleDC(hdcS)
    hbm = CreateCompatibleBitmap(hdcS, 16, 16)
    hbmOld = SelectObject(hdcM, hbm)
    hbr = CreateSolidBrush(RGB(255, 0, 255))
    hbrOld = SelectObject(hdcM, hbr)
    PatBlt hdcM, 0, 0, 16, 16, PATCOPY
    SelectObject hdcM, hbrOld
    DeleteObject hbr
    DrawIconEx hdcM, 0, 0, hIcon, 16, 16, 0, 0, DI_NORMAL
    n = 0
    For y = 0 To 15
        For x = 0 To 15
            If GetPixel(hdcM, x, y) = RGB(255, 0, 255) Then n = n + 1
        Next x
    Next y
    SelectObject hdcM, hbmOld
    DeleteObject hbm
    DeleteDC hdcM
    ReleaseDC 0, hdcS
    TransparentPixels = n
End Function
