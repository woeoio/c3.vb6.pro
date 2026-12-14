Attribute VB_Name = "B658"
Option Explicit

' 账 §56.59（C2440 桶 E）: 晚绑定读参与算术后，作为 ByVal Variant / ParamArray 实参。
' 旧发码按实参推断出的 "Variant" 做聚合提升（`vb6_VARIANT _asN = <int>`），
' ParamArray 打包又按文本里的 `L"Count"` 猜成 BSTR（`PA_SetBSTR(..., <int>)`）
' ⇒ C2440（PhotoDemon cFileDialogVista 1256/1261）。
Private Sub TakeV(ByVal v As Variant)
    Debug.Print "B658-V=" & v
End Sub

Private Sub TakeP(ParamArray xs() As Variant)
    Debug.Print "B658-P=" & xs(0)
End Sub

Public Sub Main()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d("a") = 1
    TakeV (d.Count + 100)
    TakeP d.Count + 100
    Debug.Print "B658-DONE"
End Sub
