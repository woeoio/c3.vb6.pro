Attribute VB_Name = "B630"
Option Explicit

' K387: `App` 是 VB6 的真对象 —— 裸值可以 `Set` 给 Object 变量，之后晚绑定读成员；
' 版本号来自 .vbp 的 MajorVer/MinorVer/RevisionVer，信息串来自 Version* 那几键。
' 这一形正是 VBMAN ActiveX DLL 的 Common.Version（`Set HostApp = App` → `HostApp.Major`）
' 在外部宿主里调用时的路径。
Sub Main()
    ' ① 静态折叠：App.Major 族与信息串族
    Debug.Print "B630V=" & App.Major & "." & App.Minor & "." & App.Revision
    Debug.Print "B630CN=" & App.CompanyName
    Debug.Print "B630PN=" & App.ProductName
    Debug.Print "B630FD=" & App.FileDescription
    Debug.Print "B630LC=" & App.LegalCopyright
    Debug.Print "B630LT=" & App.LegalTrademarks
    Debug.Print "B630CM=" & App.Comments
    Debug.Print "B630LP=[" & App.LogPath & "]"
    Debug.Print "B630HF=[" & App.HelpFile & "]"
    Debug.Print "B630HI=" & (App.hInstance <> 0)

    ' ② App 当值：TypeName / Is Nothing / Set 到 Object 之后晚绑定
    Debug.Print "B630TN=" & TypeName(App)
    Debug.Print "B630ISN=" & (App Is Nothing)
    Dim o As Object
    Set o = App
    Debug.Print "B630OV=" & o.Major & "." & o.Minor & "." & o.Revision
    Debug.Print "B630OP=" & (o.Path = App.Path)
    Debug.Print "B630OCN=" & o.CompanyName

    ' ③ PrevInstance 是 Boolean：按值比，不按字符串排版比
    Debug.Print "B630PI=" & (App.PrevInstance = False)

    Debug.Print "B630-DONE"
End Sub