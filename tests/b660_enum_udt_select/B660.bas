Attribute VB_Name = "B660"
Option Explicit

' 账 §56.59（C2440 桶 G）: 枚举型 UDT 成员作 Select Case 主语。
' 语义层把 `As <工程枚举>` 折成 Variant 并留下 typeRefName；C 侧字段却是 int32_t。
' 旧类型推断答 Variant ⇒ 主语按整枚槽承载 ⇒ `vb6_VARIANT _vb6_select_N = <int32_t>`
' = C2440（PhotoDemon FormMetadata 2568/2735）。
Public Enum B660Color
    B660Red = 0
    B660Blue = 1
End Enum

Public Type B660Meta
    Kind As B660Color
End Type

Public Sub Main()
    Dim m As B660Meta
    m.Kind = B660Blue
    Select Case m.Kind
    Case B660Red
        Debug.Print "B660-PICK=R"
    Case B660Blue
        Debug.Print "B660-PICK=B"
    Case Else
        Debug.Print "B660-PICK=?"
    End Select
    Debug.Print "B660-DONE"
End Sub
