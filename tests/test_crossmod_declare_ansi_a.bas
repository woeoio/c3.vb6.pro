Option Explicit
Declare Function wprivA Lib "advapi32" Alias "WritePrivateProfileStringA" (ByVal sec As String, ByVal key As String, ByVal val As String, ByVal fp As String) As Long
