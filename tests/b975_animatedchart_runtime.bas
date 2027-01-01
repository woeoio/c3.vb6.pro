Attribute VB_Name = "B975AnimatedChartRuntime"
' b975-b978: runtime regression fixture distilled from AnimatedChart (Desktop\AnimatedChart).
'   - b978 String arithmetic/Mod (oChartItem.ItemID is String; old codegen did BSTR pointer math)
'   - b978 Val("&Hxxxx") 4-digit Integer wrap (DoGradient uses Val("&h" & Hex(r) & "00"), &HCA00)
'   - b977 Collection.Add snapshots UDT with BSTR fields (ChartItem XAxisDescription)
Option Explicit

Type TBar
    ItemID As String
    XAxisDescription As String
End Type

Sub Main()
    Dim s As String
    s = "7"
    Debug.Print "B975-STR-SUB=" & CStr(s - 1)
    Debug.Print "B975-STR-MOD=" & CStr((s - 1) Mod 10)
    Debug.Print "B975-STR-MUL=" & CStr(s * 3)
    Debug.Print "B975-STR-ADD=" & CStr(s + 2)

    Debug.Print "B975-VAL4=" & CStr(Val("&HFFFF"))
    Debug.Print "B975-VALCA=" & CStr(Val("&HCA00"))
    Debug.Print "B975-VAL5=" & CStr(Val("&H10000"))

    Dim c As Collection
    Set c = New Collection
    Dim b As TBar
    b.ItemID = "1"
    b.XAxisDescription = "Bar 1"
    c.Add b
    b.ItemID = "2"
    b.XAxisDescription = "Bar 2"
    c.Add b
    Dim r As TBar
    r = c(1)
    Debug.Print "B975-UDT1=" & r.ItemID & "|" & r.XAxisDescription
    r = c(2)
    Debug.Print "B975-UDT2=" & r.ItemID & "|" & r.XAxisDescription

    Debug.Print "B975-FORMAT=" & Format(1706, "#,0")
    Debug.Print "B975-DONE"
End Sub
