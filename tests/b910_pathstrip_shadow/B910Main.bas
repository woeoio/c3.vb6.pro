Attribute VB_Name = "B910Main"
Public Declare Sub PathStripPath Lib "shlwapi.dll" Alias "PathStripPathA" (ByVal pszPath As String)
Private Function BaseName(ByVal Path As String) As String
    Call PathStripPath(Path)
    BaseName = Left$(Path, InStr(Path, Chr$(0)) - 1)
End Function
Sub Main()
    Debug.Print "910-base=" & BaseName("C:\a\b.txt")
End Sub
