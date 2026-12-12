VERSION 5.00
Begin VB.UserControl Uc789Inner 
   ClientHeight    =   900
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
   Begin B789.Uc789Leaf LeafA 
      Height          =   300
      Left            =   60
      Top             =   60
      Width           =   600
   End
   Begin B789.Uc789Leaf LeafB 
      Height          =   300
      Left            =   60
      Top             =   420
      Width           =   600
   End
End
Attribute VB_Name = "Uc789Inner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ComCtlsDemo CoolBar cluster (账 #305 第373刀): a UserControl exposes its
' ContainedControls, and ANOTHER object reads them through the UC **class type**
' (Cls789.Target As Uc789Inner) -> an early-bound direct call to
' vb6_Uc789Inner_prop_get_ContainedControls(...). Before the fix that getter handed
' back the process-wide singleton (formHwnd 0), whose owner window was resolved from
' vb6_ucCurrent = the CALLER's UC, so the enumeration returned the wrong window's
' children (ComCtlsDemo: CbrBand.Child could not find Command4/CheckBoxW1 -> those two
' CoolBar bands stayed empty). The getter must bind the collection to `me`.
Public Property Get ContainedControls() As Object
    Set ContainedControls = UserControl.ContainedControls
End Property

' The other shape of the same symbol (FrameW.ctl:1240): a bare `For Each` over the UC's
' own ContainedControls inside the .ctl itself. Same `me`, so it locks the emission
' shape (vb6_UC_ContainedControls((void*)me)) rather than the receiver binding.
Public Function OwnCount() As Long
    Dim n As Long
    Dim c As Object
    For Each c In UserControl.ContainedControls
        n = n + 1
    Next c
    OwnCount = n
End Function
