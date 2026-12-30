VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form B953Form 
   Caption         =   "B953ImageCombo"
   ClientHeight    =   2500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6000
   MaxButton       =   0
   MinButton       =   0
   ScaleHeight     =   2500
   ScaleWidth      =   6000
   StartUpPosition =   3
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   4560
      Top             =   120
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      UseMaskColor    =   -1
   End
   Begin MSComctlLib.ImageCombo ImageCombo1 
      Height          =   285
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3000
      _ExtentX        =   5292
      _ExtentY        =   503
      _Version        =   393216
      Style           =   0
      ImageList       =   "ImageList1"
      Indentation     =   12
   End
   Begin VB.Timer tmrCheck 
      Interval        =   300
      Left            =   120
      Top             =   720
   End
End
Attribute VB_Name = "B953Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare PtrSafe Function GetWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal uCmd As Long) As LongPtr
Private Declare PtrSafe Function SendMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr

Private icClick As Long
Private icChange As Long
Private icDrop As Long

Private Sub ImageCombo1_Click()
    icClick = icClick + 1
End Sub

Private Sub ImageCombo1_Change()
    icChange = icChange + 1
End Sub

Private Sub ImageCombo1_Dropdown()
    icDrop = icDrop + 1
End Sub

Private Sub tmrCheck_Timer()
    tmrCheck.Enabled = False
    Dim ok As Long
    Dim hChild As LongPtr
    Dim n As Long
    Dim cs As Long
    ok = 1
    ' Design-time .frm props persisted (Style/Indentation/ImageList)
    If ImageCombo1.Style <> 0 Then ok = 0
    If ImageCombo1.Indentation <> 12 Then ok = 0

    ImageList1.ListImages.Add , "red", LoadPicture(App.Path & "\il_red.bmp")
    ImageList1.ListImages.Add , "green", LoadPicture(App.Path & "\il_green.bmp")
    ImageList1.ListImages.Add , "blue", LoadPicture(App.Path & "\il_blue.bmp")
    Set ImageCombo1.ImageList = ImageList1

    ImageCombo1.ComboItems.Add , "k1", "Alpha", 1, 2
    ImageCombo1.ComboItems.Add , "k2", "Beta", "green"
    ImageCombo1.ComboItems.Add , "k3", "Gamma", 3, , 2

    If ImageCombo1.ComboItems.Count <> 3 Then ok = 0
    If ImageCombo1.ComboItems(1).Text <> "Alpha" Then ok = 0
    If ImageCombo1.ComboItems("k2").Text <> "Beta" Then ok = 0
    If ImageCombo1.ComboItems(2).Key <> "k2" Then ok = 0
    If ImageCombo1.ComboItems(3).Indentation <> 2 Then ok = 0
    If CStr(ImageCombo1.ComboItems(2).Image) <> "green" Then ok = 0
    If CLng(ImageCombo1.ComboItems(1).Image) <> 1 Then ok = 0

    ' ???? + Tag
    ImageCombo1.ComboItems(1).Text = "Alpha2"
    ImageCombo1.ComboItems(1).Key = "k1x"
    ImageCombo1.ComboItems(1).Tag = "tg1"
    ImageCombo1.ComboItems(1).Indentation = 1
    If ImageCombo1.ComboItems(1).Text <> "Alpha2" Then ok = 0
    If ImageCombo1.ComboItems("k1x").Index <> 1 Then ok = 0
    If CStr(ImageCombo1.ComboItems(1).Tag) <> "tg1" Then ok = 0
    If ImageCombo1.ComboItems(1).Indentation <> 1 Then ok = 0

    ' Text ???? (????)
    ImageCombo1.Text = "Beta"
    If ImageCombo1.Text <> "Beta" Then ok = 0
    If ImageCombo1.SelectedItem.Text <> "Beta" Then ok = 0
    If ImageCombo1.SelectedItem.Index <> 2 Then ok = 0
    If ImageCombo1.SelectedItem.Selected = False Then ok = 0

    hChild = GetWindow(ImageCombo1.hWnd, 5)
    If hChild = 0 Then ok = 0
    n = CLng(SendMessageW(hChild, &H146, 0, 0))          ' CB_GETCOUNT
    If n <> 3 Then ok = 0
    cs = CLng(SendMessageW(hChild, &H147, 0, 0))         ' CB_GETCURSEL
    If cs <> 1 Then ok = 0

    ' ???? Style: ??/??/?????
    ImageCombo1.Style = 2
    hChild = GetWindow(ImageCombo1.hWnd, 5)
    n = CLng(SendMessageW(hChild, &H146, 0, 0))
    cs = CLng(SendMessageW(hChild, &H147, 0, 0))
    If ImageCombo1.Style <> 2 Or n <> 3 Or cs <> 1 Then ok = 0
    If ImageCombo1.Text <> "Beta" Then ok = 0
    ImageCombo1.Style = 1
    If ImageCombo1.Style <> 1 Then ok = 0
    If ImageCombo1.Text <> "Beta" Then ok = 0
    ImageCombo1.Style = 0
    If ImageCombo1.Style <> 0 Then ok = 0
    If ImageCombo1.Text <> "Beta" Then ok = 0

    ' ????
    ImageCombo1.Locked = True
    If ImageCombo1.Locked = False Then ok = 0
    ImageCombo1.Locked = False
    If ImageCombo1.Locked = True Then ok = 0
    ImageCombo1.Indentation = 14
    If ImageCombo1.Indentation <> 14 Then ok = 0
    ImageCombo1.BackColor = &HFFFFFF
    ImageCombo1.ForeColor = 0
    If ImageCombo1.BackColor <> &HFFFFFF Then ok = 0
    If ImageCombo1.ForeColor <> 0 Then ok = 0

    ' ????: ????? ID ? CBN_* ??????
    icClick = 0
    icChange = 0
    icDrop = 0
    hChild = GetWindow(ImageCombo1.hWnd, 5)
    SendMessageW ImageCombo1.hWnd, &H111, CLngPtr(1 * 65536), hChild      ' CBN_SELCHANGE
    SendMessageW ImageCombo1.hWnd, &H111, CLngPtr(5 * 65536), hChild      ' CBN_EDITCHANGE
    SendMessageW ImageCombo1.hWnd, &H111, CLngPtr(7 * 65536), hChild      ' CBN_DROPDOWN
    If icClick <> 1 Then ok = 0
    If icChange <> 2 Then ok = 0
    If icDrop <> 1 Then ok = 0

    ' Remove / Clear
    ImageCombo1.ComboItems.Remove 2
    If ImageCombo1.ComboItems.Count <> 2 Then ok = 0
    If ImageCombo1.ComboItems(2).Text <> "Gamma" Then ok = 0
    ImageCombo1.ComboItems.Clear
    If ImageCombo1.ComboItems.Count <> 0 Then ok = 0
    ImageCombo1.ComboItems.Add , "z", "Zed", 2
    If ImageCombo1.ComboItems.Count <> 1 Then ok = 0
    If ImageCombo1.ComboItems(1).Text <> "Zed" Then ok = 0

    Debug.Print "B953-IMAGECOMBO-OK=" & CStr(ok)
    Debug.Print "B953-DONE=1"
    Unload Me
End Sub
