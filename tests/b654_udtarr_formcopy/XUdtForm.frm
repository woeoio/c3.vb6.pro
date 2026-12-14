VERSION 5.00
Begin VB.Form XUdtForm 
   Caption         =   "XUdtForm"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4680
   StartUpPosition =   3  'Windows Default
End
Attribute VB_Name = "XUdtForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_XmlEntries() As AutosaveXML
Private m_numOfXMLFound As Long

Friend Sub FillArrayWithSaveResults(ByRef dstArray() As AutosaveXML)
    ReDim dstArray(0 To m_numOfXMLFound - 1) As AutosaveXML
    Dim i As Long
    For i = 0 To m_numOfXMLFound - 1
        dstArray(i) = m_XmlEntries(i)
    Next i
End Sub

Private Sub Form_Load()
    m_numOfXMLFound = 1
    ReDim m_XmlEntries(0 To 0)
    m_XmlEntries(0).xmlPath = "p"
    m_XmlEntries(0).friendlyName = "f"
    Dim outArr() As AutosaveXML
    FillArrayWithSaveResults outArr
    Debug.Print "B654-NAME=" & outArr(0).friendlyName
End Sub
