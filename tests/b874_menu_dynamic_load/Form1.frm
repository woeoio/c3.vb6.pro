VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "B874"
   ClientHeight    =   3000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   Begin VB.Menu menuFile 
      Caption         =   "File"
      Begin VB.Menu itemNew 
         Caption         =   "New"
      End
      Begin VB.Menu submenuOpen 
         Caption         =   "Open"
         Begin VB.Menu itemOpen 
            Caption         =   ""
            Index           =   0
         End
      End
      Begin VB.Menu itemSave 
         Caption         =   "Save"
      End
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare PtrSafe Function GetMenu Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare PtrSafe Function GetSubMenu Lib "user32" (ByVal hMenu As LongPtr, ByVal nPos As Long) As LongPtr
Private Declare PtrSafe Function GetMenuItemID Lib "user32" (ByVal hMenu As LongPtr, ByVal nPos As Long) As LongPtr
Private Declare PtrSafe Function SendMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr

Private mClicked As Boolean
Private mClickedIdx As Long
Private mClickedCap As String
Private mSaveFired As Boolean

Private Sub itemOpen_Click(Index As Integer)
    mClicked = True
    mClickedIdx = Index
    mClickedCap = itemOpen(Index).Caption
End Sub

Private Sub itemSave_Click()
    mSaveFired = True
End Sub

Private Sub menuFile_Click()
    Dim i As Long
    Dim k As Long
    Dim nm As String

    i = itemOpen.UBound
    Do While i >= 0
        itemOpen(i).Caption = vbNullString
        If i <> 0 Then Unload itemOpen(i)
        i = i - 1
    Loop

    k = 0
    nm = Dir(App.Path & "/")
    Do While Len(nm) <> 0
        If Right$(LCase$(nm), 5) = ".node" Then
            If k <> 0 Then Load itemOpen(k)
            itemOpen(k).Caption = nm
            k = k + 1
        End If
        nm = Dir
    Loop
End Sub

Private Function NodePairOk() As Boolean
    Dim c0 As String
    Dim c1 As String
    c0 = itemOpen(0).Caption
    c1 = itemOpen(1).Caption
    If c0 = "b874_alpha.node" And c1 = "b874_beta.node" Then NodePairOk = True
    If c0 = "b874_beta.node" And c1 = "b874_alpha.node" Then NodePairOk = True
End Function

Private Sub OpenFilePopup()
    Dim hMenu As LongPtr
    Dim hFile As LongPtr
    hMenu = GetMenu(Me.hWnd)
    hFile = GetSubMenu(hMenu, 0)
    SendMessageW Me.hWnd, &H117, hFile, 0
End Sub

Private Sub Form_Load()
    Dim d As String
    Dim hFile As LongPtr
    Dim hSubOpen As LongPtr
    Dim dynId As LongPtr

    d = App.Path
    Open d & "\b874_alpha.node" For Output As #1
    Print #1, "a"
    Close #1
    Open d & "\b874_beta.node" For Output As #2
    Print #2, "b"
    Close #2
    Open d & "\b874_gamma.txt" For Output As #3
    Print #3, "g"
    Close #3

    OpenFilePopup
    Debug.Print "B874-UB1=" & CStr(itemOpen.UBound)
    Debug.Print "B874-NODE1=" & CStr(NodePairOk())

    hFile = GetSubMenu(GetMenu(Me.hWnd), 0)
    hSubOpen = GetSubMenu(hFile, 1)
    dynId = GetMenuItemID(hSubOpen, 1)
    SendMessageW Me.hWnd, &H111, dynId, 0
    Debug.Print "B874-CLICK=" & CStr(mClicked And mClickedIdx = 1 And Len(mClickedCap) > 0)
    Debug.Print "B874-NOSAVE=" & CStr(Not mSaveFired)

    itemOpen(0).Caption = vbNullString
    Debug.Print "B874-CLR=" & CStr(Len(itemOpen(0).Caption) = 0)

    Kill d & "\b874_alpha.node"
    OpenFilePopup
    Debug.Print "B874-UB2=" & CStr(itemOpen.UBound)
    Debug.Print "B874-C0=" & CStr(itemOpen(0).Caption = "b874_beta.node")

    Kill d & "\b874_beta.node"
    Kill d & "\b874_gamma.txt"
    Debug.Print "B874-DONE"
    Unload Me
End Sub