VERSION 5.00
Begin VB.UserControl X679Uc 
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4680
End
Attribute VB_Name = "X679Uc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' §56.66 (438 语义刀续): PhotoDemon pdCanvas.ctl:971 同形 ——
'   Main.bas:553  Zoom.PopulateZoomDropdown FormMain.MainCanvas(0).GetZoomDropDownReference
' 值语境里 `控件.公有Function`（零参）就是一次函数调用；以前运行期只在 Call 站
' 查 UC 的方法表，GetProp 站不查 ⇒ 438 "Object doesn't support this property or method"
' ⇒ FormMain_Load 整个中止。
' 判据：零参、**无显式返回类型**（返回 Variant）的公有 Function，以及**返回对象档**
' （工程类 / 工程内 UC）的公有 Function —— 后者旧判据按「有显式类型就不发」整条挡在
' 表外（`Public Function F() As <同一枚 UC>` 实测 438），现在按 retBox 分类后入表；
' 返回标量/字符串/日期的仍不桥（需按值拆箱，属另一档，本夹具不钉）。
Public Function ZoomIndex()
    ZoomIndex = 7
End Function

' 返回**本 UC 实例**的公有 Function：进 ucMethods 表，装箱走
' vb6_VariantFromProjectInstanceOrHost（UC 不在 coclass 身份表 ⇒ 走宿主包装）。
Public Function SelfRef() As X679Uc
    Set SelfRef = Me
End Function
