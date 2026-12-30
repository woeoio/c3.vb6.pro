VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Cls943"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' b943: APIBible clsSearchAPI has earlier methods with `ResultItem As Recordset`
' and later GetFunction(..., ResultItem() As String) does `ResultItem = strTempText`.
' Old formal bookkeeping left the stale typed-COM entry for "resultitem" across
' procedures, so the array assignment emitted a COM default-property write
' (vb6_ComSetProp((void*)ResultItem, L"Fields", ...)) and left caller's array empty.
Public Sub TakeRs(ResultItem As ADODB.Recordset)
End Sub

Public Function FillArray(ResultItem() As String) As Boolean
    Dim tmp(0 To 1) As String
    tmp(0) = "X"
    tmp(1) = "Y"
    ResultItem = tmp
    FillArray = True
End Function
