VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "OptHost"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private m_List As IOpt

' 注意: 入参取具体实现类 —— 「Set 接口槽 = 接口形参」那一形今天另有
' C2039 缺口（ifaceViewOfExpr 不认形参），与本夹子要钉的缺参不是同一件事。
Public Sub Attach(ByVal x As OptImpl)
    Set m_List = x
End Sub

' 账 §56.57 缺口①：`Set 接口槽 = 接口形参` —— x 的 C 类型是 vb6_ivref_IOpt*，
' 但 Set 右值那条腿把它当类实例，发成 `&((vb6_cls_IOpt*)x)->__iv_IOpt` ⇒ C2039。
Public Sub AttachIface(ByVal x As IOpt)
    Set m_List = x
End Sub

' 账 §56.57（C2198 族）：接口槽的函数指针类型带 `int _has_Cancel` 尾参
' （ivParamDecls），thunk 也按同一序转发；调用点不补尾标记 ⇒
' "function through pointer: too few arguments"。
' PhotoDemon pdMRUManager.c 83/132/217 的三条 BeforeListLoad/BeforeListSave/
' BeforeFileAdded 都是这一格。
Public Function Run() As Boolean
    Dim childCancel As Boolean
    m_List.DoIt "x", childCancel
    Run = childCancel
End Function
