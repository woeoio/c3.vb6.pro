Attribute VB_Name = "Mod781"
Option Explicit

Private Type SH781
    Key As String
End Type

Sub Main()
    ' PPCoolBarBands.pag:608 cluster: IIf whose selected branch is a UDT String
    ' field read (text "VB6_SA_AT(...).Key"). isBstrResult (text-prefix only) does
    ' not recognize it, so before the fix the IIf fell to the '.' -> IIfDouble
    ' branch and fed a BSTR into a double param -> cl C2440. Fix 359 also infers
    ' String from the AST, routing to vb6_IIfBSTR.
    Dim a(2) As SH781
    a(1).Key = "K"
    Dim s As String
    s = IIf(1 <> 2, a(1).Key, vbNullString)
    Debug.Print "B781-" & s & "-DONE"
End Sub
