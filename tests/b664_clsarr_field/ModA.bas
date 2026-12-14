Attribute VB_Name = "ModA"
Option Explicit
' §56.64 (C2223 桶): PhotoDemon PDImages.c:364/444/457 同形 ——
'   `m_PDImages(i).imageID`
' 模块级类数组与局部类数组都要 cast 回类指针后再读/写字段。
Private m_Things() As Thing
Private m_One As Thing

Public Sub SetID()
    ReDim m_Things(0 To 1)
    m_Things(0).imageID = 7
    m_One.imageID = 9
End Sub

Public Sub SetID2()
    Dim a() As Thing
    ReDim a(0 To 1)
    a(0).imageID = 8
End Sub
