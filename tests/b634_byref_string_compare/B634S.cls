VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "B634S"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Function IsEmptyByRef(Text As String) As Boolean
    Text = Trim(Text)
    IsEmptyByRef = (Text = "")
End Function

Public Function IsEmptyByVal(ByVal Text As String) As Boolean
    IsEmptyByVal = (Trim(Text) = "")
End Function

Public Function IsEmptyConst(Text As String) As Boolean
    IsEmptyConst = (Text = "")
End Function

Public Function TrimLen(Text As String) As Long
    TrimLen = Len(Trim(Text))
End Function

Public Function TrimEx(ByRef Text As String, Optional IsLeft As Boolean = True, Optional IsRight As Boolean = True) As String
    TrimEx = Trim(Text)
End Function

Public Function IsEmptySelf(Text As String) As Boolean
    Text = TrimEx(Text)
    IsEmptySelf = (Text = "")
End Function

Public Function AfterTrim(Text As String) As String
    Text = TrimEx(Text)
    AfterTrim = Text
End Function

Public Function SelfSp(Text As String) As Boolean
    Text = TrimEx(Text)
    SelfSp = (Text = "")
End Function