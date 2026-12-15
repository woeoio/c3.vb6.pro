Attribute VB_Name = "Mod419"
Option Explicit

' 账 #305 blade-419: 复刻 McListBox 图标链的确定性复现。
' Declare As IUnknown 出参 -> As StdPicture 函数返回 -> Collection.Add(miss)/Item(hit)
' -> Set mIcon 反复复用。目标是逼出 raw IPicture 的过度释放/双重释放 -> heap abort。

Private Type SHFILEINFO
    hIcon As Long
    iIcon As Long
    dwAttributes As Long
    szDisplayName As String * 256
    szTypeName As String * 80
End Type
Private Type PICDESC_ICON
    cbSizeofstruct As Long
    picType As Long
    hIcon As Long
End Type
Private Declare Function SHGetFileInfo Lib "shell32.dll" Alias "SHGetFileInfoA" ( _
    ByVal pszPath As String, ByVal a As Long, psfi As SHFILEINFO, _
    ByVal cbFileInfo As Long, ByVal uFlags As Long) As Long
Private Declare Function OleCreatePictureIndirect Lib "oleaut32.dll" ( _
    lpPicDesc As PICDESC_ICON, riid As Any, ByVal fOwn As Long, ppv As IUnknown) As Long

Private icons As Collection

' GetFileIcon 形: 写函数返回变量 (raw IUnknown/IPicture)
Private Function GetFileIcon(ByVal sPath As String) As StdPicture
    Dim shi As SHFILEINFO
    SHGetFileInfo sPath, 0, shi, Len(shi), &H100
    Dim pd As PICDESC_ICON
    pd.cbSizeofstruct = Len(pd)
    pd.picType = 3
    pd.hIcon = shi.hIcon
    Dim iid(0 To 15) As Byte          ' IID_IUnknown (McListBox 手拼那形)
    iid(8) = &HC0: iid(15) = &H46
    Call OleCreatePictureIndirect(pd, iid(0), 1, GetFileIcon)
End Function

' GetIcon 形: hit -> Item 取; miss -> Add 再取

Private Function GetIcon(ByVal key As String) As StdPicture
    Set GetIcon = icons(key)
End Function


' DrawPicture 形: picture 作参数传入读属性
Private Sub Touch(mPicture As StdPicture, ByRef oType As Long)
    oType = mPicture.Type
End Sub

Sub Main()
    Set icons = New Collection
    Dim j As Long
    For j = 1 To 7
        icons.Add GetFileIcon("C:\"), "k" & CStr(j)
    Next j
    Dim i As Long, k As String, t As Long
    Dim p As StdPicture
    For i = 1 To 600
        k = "k" & CStr((i Mod 7) + 1)
        Set p = GetIcon(k)
        Call Touch(p, t)
        Dim churn As String : churn = String(4000, 66)
        If t <> 3 Then
            Debug.Print "AB-CORRUPT i=" & i & " type=" & t
            Debug.Print "AB-DONE"
            Exit Sub
        End If
    Next i
    Debug.Print "AB-OK=1"
    Debug.Print "AB-DONE"
End Sub
    Dim p2 As StdPicture
