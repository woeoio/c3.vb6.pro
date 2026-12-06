Attribute VB_Name = "Module3"
Option Explicit

Public Sub Main()
    Debug.Print "T1>=0:" & (Module1.Tick() >= 0)
    Module1.Sleep0
    Debug.Print "SLEEP-OK"
    Debug.Print "ERR=" & Module1.Missing()
    Debug.Print "T2>=0:" & (Module2.Tick2() >= 0)
    Debug.Print "PUB>=0:" & (Module2.PubTick() >= 0)
    Debug.Print "B673-DONE"
End Sub
