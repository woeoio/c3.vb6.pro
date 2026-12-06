VERSION 5.00
Begin VB.UserControl B665Host 
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4680
   Begin b665.B665Child kid 
      Height          =   300
      Left            =   120
      Top             =   120
      Width           =   2400
   End
End
Attribute VB_Name = "B665Host"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' §56.64 (C2036 桶): PhotoDemon pdNavigator.ctl:480 同形 ——
'   `totalTime = totalTime + navInner.GetFrameTimeInMS(i)`
' 设计期子控件是**工程内 UserControl** (.ctl 宿主只登记 knownFormControlTypeNames_),
' 成员若是该 UC 的带参方法，必须走通用晚绑定 vb6_ComCall，不能走"属性 + Item"档。
Public Sub Tick()
    Dim t As Long
    Dim i As Long
    t = t + kid.GetVal(i)
    kid.Bump i
End Sub
