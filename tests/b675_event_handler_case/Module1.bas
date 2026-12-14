Attribute VB_Name = "Module1"
Option Explicit

Public Sub Main()
    Load Form1               ' 建实例 + 建控件; Form_Load 里接上 WithEvents 源
    Form1.Go
    Debug.Print "WITHEV:" & Form1.Last
    Form1.PokeOK
    Debug.Print "UCTHUNK:" & Form1.Last
    Unload Form1
    Debug.Print "B675-DONE"
End Sub
