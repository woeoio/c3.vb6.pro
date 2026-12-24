VERSION 5.00
Begin VB.UserControl Uc405 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
End
Attribute VB_Name = "Uc405"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Regression fixture (账 #305 第四百五刀): indexed Property Let whose Long value-param is fed a
' mixed-branch IIf -> vb6_IIfVariant. Mirrors McListBox.ctl `Property Let SBValue(ByVal eBar As
' ..., ByVal iValue As Long)` (:3283) written as `SBValue(efsVertical) = IIf(SBValue(..)=0, 0,
' m_SelItem)` (:975/1451/1560/1603). The IIf's two branches are Integer(0) + Long(m_SelItem), so C3
' types it Variant and the arg was pushed straight into the int32_t param -> C2440 (x4).
Private m_Sel As Long

Public Property Get Idx(ByVal e As Long) As Long
    Idx = m_Sel
End Property

Public Property Let Idx(ByVal e As Long, ByVal iValue As Long)
    m_Sel = iValue
End Property

Private Sub UserControl_Initialize()
    m_Sel = 7
    Idx(0) = IIf(m_Sel = 0, 0, m_Sel)
    Idx(1) = IIf(m_Sel = 7, m_Sel, 123)
    Debug.Print "B405-V1=" & Idx(0)
    Debug.Print "B405-V2=" & Idx(1)
End Sub
