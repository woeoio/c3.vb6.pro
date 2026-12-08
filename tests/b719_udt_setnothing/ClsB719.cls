VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ClsB719"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' b719: 最小项目类 —— 供 UDT 对象字段 `As ClsB719` 引用。
' 语义层 mi.type=Variant + typeRefName="ClsB719"，C 侧是 vb6_cls_ClsB719*。
Public m_val As Long

Public Function Ping() As Long
    Ping = m_val
End Function