VERSION 5.00
Begin VB.UserControl B696Uc 
   ClientHeight    =   300
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   600
End
Attribute VB_Name = "B696Uc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' 只为让「第 65 枚实例是不是真的建出来了」可判:
' 旧实例表 (64) 满载时 HostCreate 交 NULL, 这里读 m_Seq 会落在 NULL+偏移 ⇒ AV。
Private m_Seq As Long

Public Property Get Seq() As Long
    Seq = m_Seq
End Property

Public Property Let Seq(ByVal newValue As Long)
    m_Seq = newValue
End Property
