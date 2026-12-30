VERSION 5.00
Begin VB.UserControl Uc939Img 
   ClientHeight    =   600
   ClientWidth     =   800
End
Attribute VB_Name = "Uc939Img"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' b939: APIBible MyImageList.ListImages(ByVal vIndex As Long) is a
' parameterized Public Property Get on a designer UserControl and is invoked
' late-bound through an Object variable (`m_ImageList.ListImages(idx)`).
' Old UC host method bridge only registered 0-arg Property Gets -> 438.
Private m_Names(0 To 2) As String

Private Sub UserControl_Initialize()
    m_Names(0) = "zero"
    m_Names(1) = "one"
    m_Names(2) = "two"
End Sub

Public Property Get ListImages(ByVal vIndex As Long) As String
    ListImages = m_Names(vIndex)
End Property
