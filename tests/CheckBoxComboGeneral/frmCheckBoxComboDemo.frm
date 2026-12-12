VERSION 5.00
Begin VB.Form frmCheckBoxComboDemo 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "CheckBoxCombo 1.4.1 -  [Demo]"
   ClientHeight    =   6960
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   8280
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmCheckBoxComboDemo.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   6960
   ScaleWidth      =   8280
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "CheckBoxCombo Demonstration Sample"
      Height          =   6735
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8055
      Begin VB.CheckBox chkOnListSearch 
         Caption         =   "Enable list search"
         Height          =   375
         Left            =   2160
         TabIndex        =   26
         Top             =   4320
         Width           =   1575
      End
      Begin VB.PictureBox Picture1 
         BorderStyle     =   0  'None
         Height          =   1335
         Left            =   4080
         ScaleHeight     =   1335
         ScaleWidth      =   3735
         TabIndex        =   39
         TabStop         =   0   'False
         Top             =   3960
         Width           =   3735
         Begin VB.Frame Frame3 
            Caption         =   "Longest Text Display Mode Example"
            Height          =   1335
            Left            =   0
            TabIndex        =   40
            Top             =   0
            Width           =   3735
            Begin VB.PictureBox Picture5 
               BorderStyle     =   0  'None
               Height          =   375
               Left            =   240
               ScaleHeight     =   375
               ScaleWidth      =   3375
               TabIndex        =   41
               TabStop         =   0   'False
               Top             =   360
               Width           =   3375
               Begin VB.OptionButton optLongestTextMode 
                  Caption         =   "Autosized"
                  Height          =   255
                  Index           =   2
                  Left            =   2160
                  TabIndex        =   44
                  Top             =   0
                  Width           =   1215
               End
               Begin VB.OptionButton optLongestTextMode 
                  Caption         =   "Scrolled"
                  Height          =   255
                  Index           =   1
                  Left            =   960
                  TabIndex        =   43
                  Top             =   0
                  Width           =   975
               End
               Begin VB.OptionButton optLongestTextMode 
                  Caption         =   "None"
                  Height          =   255
                  Index           =   0
                  Left            =   0
                  TabIndex        =   42
                  Top             =   0
                  Value           =   -1  'True
                  Width           =   855
               End
            End
            Begin prjCheckBoxCombo.CheckBoxCombo CheckBoxCombo2 
               Height          =   315
               Left            =   1440
               TabIndex        =   45
               Top             =   840
               Width           =   2055
               _ExtentX        =   3625
               _ExtentY        =   556
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Tahoma"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
         End
      End
      Begin VB.PictureBox Picture4 
         BorderStyle     =   0  'None
         Height          =   1335
         Left            =   240
         ScaleHeight     =   1335
         ScaleWidth      =   3495
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   5350
         Width           =   3495
         Begin VB.CheckBox chkSelectAll 
            Caption         =   "Select all items"
            Height          =   255
            Left            =   0
            TabIndex        =   30
            Top             =   440
            Width           =   1575
         End
         Begin VB.CommandButton cmdReset 
            Caption         =   "Reset All"
            Height          =   650
            Left            =   2520
            TabIndex        =   35
            Top             =   0
            Width           =   855
         End
         Begin VB.CommandButton cmdAdd 
            Caption         =   "Add"
            Height          =   375
            Left            =   980
            TabIndex        =   32
            Top             =   800
            Width           =   735
         End
         Begin VB.CommandButton cmdRemove 
            Caption         =   "Remove"
            Height          =   375
            Left            =   1820
            TabIndex        =   33
            Top             =   800
            Width           =   735
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "Clear"
            Height          =   375
            Left            =   2640
            TabIndex        =   34
            Top             =   800
            Width           =   735
         End
         Begin VB.CommandButton cmdSelectList 
            Caption         =   "Select List"
            Height          =   375
            Left            =   0
            TabIndex        =   31
            Top             =   800
            Width           =   900
         End
         Begin prjCheckBoxCombo.CheckBoxCombo CheckBoxCombo1 
            Height          =   315
            Left            =   0
            TabIndex        =   29
            Top             =   0
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   556
            DefaultText     =   "---Select Countries---"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
      End
      Begin VB.PictureBox Picture3 
         BorderStyle     =   0  'None
         Height          =   375
         Left            =   720
         ScaleHeight     =   375
         ScaleWidth      =   2895
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   3840
         Width           =   2895
         Begin VB.OptionButton optFont 
            Caption         =   "Arial"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   2
            Left            =   2160
            TabIndex        =   23
            Top             =   0
            Width           =   750
         End
         Begin VB.OptionButton optFont 
            Caption         =   "Verdana"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   1
            Left            =   1080
            TabIndex        =   22
            Top             =   0
            Width           =   1020
         End
         Begin VB.OptionButton optFont 
            Caption         =   "Tahoma"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   21
            Top             =   0
            Value           =   -1  'True
            Width           =   880
         End
      End
      Begin VB.PictureBox Picture2 
         BorderStyle     =   0  'None
         Height          =   1095
         Left            =   240
         ScaleHeight     =   1095
         ScaleWidth      =   3495
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   1800
         Width           =   3495
         Begin VB.OptionButton optSort 
            Caption         =   "Sort Alphabetically (ascending)"
            Height          =   255
            Index           =   1
            Left            =   0
            TabIndex        =   6
            Top             =   360
            Width           =   2655
         End
         Begin VB.OptionButton optSort 
            Caption         =   "Sort Inverse-Alphabetically (descending)"
            Height          =   255
            Index           =   2
            Left            =   0
            TabIndex        =   7
            Top             =   720
            Width           =   3495
         End
         Begin VB.OptionButton optSort 
            Caption         =   "Not Sorted"
            Height          =   255
            Index           =   0
            Left            =   0
            TabIndex        =   5
            Top             =   0
            Value           =   -1  'True
            Width           =   1815
         End
      End
      Begin VB.Frame Frame5 
         BorderStyle     =   0  'None
         Height          =   375
         Left            =   1080
         TabIndex        =   14
         Top             =   3240
         Width           =   1455
         Begin VB.OptionButton optForeColor 
            BackColor       =   &H80000008&
            Height          =   195
            Index           =   0
            Left            =   120
            Style           =   1  'Graphical
            TabIndex        =   15
            Top             =   120
            Value           =   -1  'True
            Width           =   195
         End
         Begin VB.OptionButton optForeColor 
            BackColor       =   &H00404080&
            Height          =   195
            Index           =   1
            Left            =   360
            Style           =   1  'Graphical
            TabIndex        =   16
            Top             =   120
            Width           =   195
         End
         Begin VB.OptionButton optForeColor 
            BackColor       =   &H00404000&
            Height          =   195
            Index           =   2
            Left            =   600
            Style           =   1  'Graphical
            TabIndex        =   17
            Top             =   120
            Width           =   195
         End
         Begin VB.OptionButton optForeColor 
            BackColor       =   &H00400040&
            Height          =   195
            Index           =   3
            Left            =   840
            Style           =   1  'Graphical
            TabIndex        =   18
            Top             =   120
            Width           =   195
         End
         Begin VB.OptionButton optForeColor 
            BackColor       =   &H00800000&
            Height          =   195
            Index           =   4
            Left            =   1080
            Style           =   1  'Graphical
            TabIndex        =   19
            Top             =   120
            Width           =   195
         End
      End
      Begin VB.Frame Frame4 
         BorderStyle     =   0  'None
         Height          =   375
         Left            =   1080
         TabIndex        =   8
         Top             =   2880
         Width           =   1455
         Begin VB.OptionButton optBackColor 
            BackColor       =   &H80000005&
            Height          =   195
            Index           =   0
            Left            =   120
            Style           =   1  'Graphical
            TabIndex        =   9
            Top             =   120
            Value           =   -1  'True
            Width           =   195
         End
         Begin VB.OptionButton optBackColor 
            BackColor       =   &H00C0C0FF&
            Height          =   195
            Index           =   1
            Left            =   360
            Style           =   1  'Graphical
            TabIndex        =   10
            Top             =   120
            Width           =   195
         End
         Begin VB.OptionButton optBackColor 
            BackColor       =   &H00C0FFFF&
            Height          =   195
            Index           =   2
            Left            =   600
            Style           =   1  'Graphical
            TabIndex        =   11
            Top             =   120
            Width           =   195
         End
         Begin VB.OptionButton optBackColor 
            BackColor       =   &H00FFFFC0&
            Height          =   195
            Index           =   3
            Left            =   840
            Style           =   1  'Graphical
            TabIndex        =   12
            Top             =   120
            Width           =   195
         End
         Begin VB.OptionButton optBackColor 
            BackColor       =   &H00FFC0C0&
            Height          =   195
            Index           =   4
            Left            =   1080
            Style           =   1  'Graphical
            TabIndex        =   13
            Top             =   120
            Width           =   195
         End
      End
      Begin VB.CheckBox chkVisible 
         Caption         =   "Visible"
         Height          =   375
         Left            =   1250
         TabIndex        =   25
         Top             =   4320
         Width           =   975
      End
      Begin VB.CheckBox chkEnable 
         Caption         =   "Enabled"
         Height          =   375
         Left            =   240
         TabIndex        =   24
         Top             =   4320
         Width           =   975
      End
      Begin VB.TextBox txtDelimiter 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2400
         TabIndex        =   3
         Top             =   1320
         Width           =   1215
      End
      Begin VB.TextBox txtDefaultText 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1440
         TabIndex        =   1
         Top             =   360
         Width           =   2175
      End
      Begin VB.CheckBox chkSelectAllRC 
         Caption         =   "Select/unselect all items on right-click on list"
         Height          =   375
         Left            =   240
         TabIndex        =   27
         Top             =   4680
         Width           =   3495
      End
      Begin VB.TextBox txtSelectedIndexes 
         Appearance      =   0  'Flat
         Height          =   615
         Left            =   4080
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   38
         Top             =   3120
         Width           =   3735
      End
      Begin VB.TextBox txtSelectedItemData 
         Appearance      =   0  'Flat
         Height          =   615
         Left            =   4080
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   37
         Top             =   2160
         Width           =   3735
      End
      Begin VB.TextBox txtSelectedText 
         Appearance      =   0  'Flat
         Height          =   1215
         Left            =   4080
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   36
         Top             =   600
         Width           =   3735
      End
      Begin VB.TextBox txtDisplayItems 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2400
         TabIndex        =   2
         Top             =   840
         Width           =   1215
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Selected Count:"
         Height          =   195
         Left            =   6140
         TabIndex        =   56
         Top             =   360
         Width           =   1155
      End
      Begin VB.Label lblSelectedCount 
         AutoSize        =   -1  'True
         Caption         =   "0"
         ForeColor       =   &H00008000&
         Height          =   195
         Left            =   7365
         TabIndex        =   57
         Top             =   360
         Width           =   90
      End
      Begin VB.Line Line4 
         BorderColor     =   &H00C0C0C0&
         X1              =   240
         X2              =   3600
         Y1              =   5160
         Y2              =   5160
      End
      Begin VB.Line Line3 
         BorderColor     =   &H00C0C0C0&
         X1              =   4080
         X2              =   7800
         Y1              =   5400
         Y2              =   5400
      End
      Begin VB.Line Line2 
         BorderColor     =   &H00C0C0C0&
         X1              =   4080
         X2              =   7800
         Y1              =   3840
         Y2              =   3840
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00C0C0C0&
         X1              =   3840
         X2              =   3840
         Y1              =   360
         Y2              =   6520
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Delimiter:"
         Height          =   195
         Left            =   240
         TabIndex        =   55
         Top             =   1320
         Width           =   675
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Font:"
         Height          =   195
         Left            =   240
         TabIndex        =   54
         Top             =   3840
         Width           =   390
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Default Text:"
         Height          =   195
         Left            =   240
         TabIndex        =   53
         Top             =   360
         Width           =   960
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "ForeColor:"
         Height          =   195
         Left            =   240
         TabIndex        =   52
         Top             =   3360
         Width           =   765
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "BackColor:"
         Height          =   195
         Left            =   240
         TabIndex        =   51
         Top             =   3000
         Width           =   765
      End
      Begin VB.Label lblInfo 
         Appearance      =   0  'Flat
         Caption         =   "Description of each control goes here for your information, when you move the mouse pointer to them."
         ForeColor       =   &H000000C0&
         Height          =   1020
         Left            =   4080
         TabIndex        =   50
         Top             =   5520
         Width           =   3735
      End
      Begin VB.Label Label4 
         Caption         =   "Selected Item Indexes/numbers:"
         Height          =   255
         Left            =   4080
         TabIndex        =   49
         Top             =   2880
         Width           =   3495
      End
      Begin VB.Label Label3 
         Caption         =   "Selected ItemData:"
         Height          =   255
         Left            =   4080
         TabIndex        =   48
         Top             =   1920
         Width           =   2175
      End
      Begin VB.Label Label2 
         Caption         =   "Selected Text:"
         Height          =   255
         Left            =   4080
         TabIndex        =   47
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Number of items to display:"
         Height          =   195
         Left            =   240
         TabIndex        =   46
         Top             =   840
         Width           =   1965
      End
   End
End
Attribute VB_Name = "frmCheckBoxComboDemo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'==========================================
'=        CheckBoxCombo 1.4.1 Demo        =
'==========================================
'=  Developer: P. G. B. Prasanna          =
'=  (A Software Developer from Sri Lanka) =
'=  E-mail: pgbsoft@gmail.com             =
'==========================================

'**************************************************************************************************
'* Please note that, though this sample demo application purposely shows how you can effectively  *
'* use CheckBoxCombo with some of its properties at run-time, any of its supported properties     *
'* can be freely set at design-time, the way you want in your projects.                           *
'*                                                                                                *
'* Eg: You can set [Sorted] property of CheckBoxCombo as you wish at design-time.                 *
'*                                                                                                *
'* Also, note that, you should enable visual styles via the manifest in your projects also to get *
'* the maximum output of this user control. [See how visual styles are enabled in this demo.]     *
'**************************************************************************************************

Option Explicit

Private Sub Form_Initialize()
    InitializeStyles
End Sub

Private Sub Form_Load()

    'Clear display TextBoxes
    txtSelectedText.Text = ""
    txtSelectedItemData.Text = ""
    txtSelectedIndexes.Text = ""
    
    'Set some initial values at runtime
    txtDefaultText.Text = "---Select Countries---"
    txtDisplayItems.Text = "20"
    txtDelimiter.Text = ","
    
    optSort(0).Value = True
    optBackColor(0).Value = True
    optForeColor(0).Value = True
    optFont(0).Value = True
    optLongestTextMode(0).Value = True
    
    chkEnable.Value = 1
    chkVisible.Value = 1
    chkOnListSearch.Value = 0
    chkSelectAllRC.Value = 1
    chkSelectAll.Value = 0
    
    'Sort the items of CheckBoxCombo1 alphabetically
    'CheckBoxCombo1.Sorted = Alphabetical
    
    'Fill our CheckBoxCombo controls with items
    CheckBoxCombo1.Clear: FillCountryList
    CheckBoxCombo2.Clear: FillItemList
    'CheckBoxCombo2.Font.Underline = True
    
    'Set all items of CheckBoxCombo2 to display when the drop-down is shown or
    'you can set this value as you wish even in design-time
    CheckBoxCombo2.ItemsToDisplay = CheckBoxCombo2.ListCount
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    TerminateStyles
End Sub

'Here we add an item to the CheckBoxCombo1
Private Sub cmdAdd_Click()
    
    Dim arrCountryList2(4) As String
    
    arrCountryList2(0) = "Australia"
    arrCountryList2(1) = "India"
    arrCountryList2(2) = "Egypt"
    arrCountryList2(3) = "Germany"
    arrCountryList2(4) = "Italy"
    
    Randomize
    
    Dim ri As Integer
    ri = Int(UBound(arrCountryList2) * Rnd) + 1

    Dim sInput As String
    sInput = ""
    
    sInput = InputBox("Please add country to the drop-down list?", _
    "Add Country", arrCountryList2(ri))
    
    If sInput <> "" Then
        'We may check whether the item being entered is already available or
        'simply add the item without checking this, if you wish
        If CheckBoxCombo1.FindItem(sInput) > -1 Then
            MsgBox "Country already exists": Call cmdAdd_Click
        Else
            'Add the item to the list with ItemData
            CheckBoxCombo1.AddItem sInput, CheckBoxCombo1.ListCount + 1
            MsgBox "Country: " & sInput & " successfully added at index: " & CheckBoxCombo1.ListCount - 1
            Call cmdAdd_Click
        End If
    End If
    
End Sub

'Here we can remove an item from the CheckBoxCombo1 based on its index or the item itself
Private Sub cmdRemove_Click()

    Dim sInput As Variant
    sInput = ""
    
    'sInput contains the index or the item itself to be removed
    sInput = InputBox("Please put an item index between (0 to " & CheckBoxCombo1.ListCount - 1 & ") or an item to remove a country from the drop-down list." _
    & vbCrLf & vbCrLf & "Tip: You can even type a country name here.", _
    "Remove Country", CheckBoxCombo1.ListCount - 1)
    
    If sInput <> "" Then
        'If the item is succefully removed
        If IsNumeric(sInput) Then _
        sInput = CInt(sInput)
        
        If CheckBoxCombo1.RemoveItem(sInput) > -1 Then
            MsgBox "Index or Item: " & sInput & " successfully removed."
            cmdRemove_Click
        Else
            MsgBox "Error in removing Index or Item: " & sInput
        End If
    End If
    
End Sub

Private Sub cmdClear_Click()
    CheckBoxCombo1.Clear 'This is how we clear the drop-down list of the control
End Sub

Private Sub cmdSelectList_Click()

    Dim sInput As String
    
    'CheckBoxCombo1.Delimiter = ","
    'txtDelimiter.Text = ","
    
    sInput = InputBox("Please put Items or Indexes between (0 to " & CheckBoxCombo1.ListCount - 1 & ") seperated by the delimiter [" & CheckBoxCombo1.Delimiter & "] to select countries in the list." & vbCrLf & vbCrLf & "Note: You can set the indexes as well. Just see the code block or the documentation.", _
    "Select Countries", Replace("Finland,Jamaica,France,Denmark,Yemen", ",", CheckBoxCombo1.Delimiter))
    
    If sInput <> "" Then
       'Unselect the previously selected items, if any (purposely done for this example)
       CheckBoxCombo1.SelectAll (False)
       
       'Select item(s) by the given item(s)
       Call CheckBoxCombo1.SelectList(sInput, Item)
       
       'If you want to Unselect item(s) by the given item(ss),
       'use the method as follows
       
       'Call CheckBoxCombo1.SelectList(sInput, Item, False)
       
       'if you want to select items by the indexes, just use
       'Call CheckBoxCombo1.SelectList(sInput)
       
       'To unselect items by the indexes, use the following
       'Call CheckBoxCombo1.SelectList(sInput, Index, False)
       
    End If
    
End Sub

'Restore any changes applied
Private Sub cmdReset_Click()
   Call Form_Load
End Sub

Private Sub chkSelectAll_Click()
      
    'We can easily select/unselect all items of CheckBoxCombo1
    
    'See how CBCUpdate property is set here,
    'before selecting/unselecting all the items in the list
    'This is  done here for demonstation purpose,
    'otherwise no need to set CBCUpdate property for small lists
    CheckBoxCombo1.CBCUpdate = False
    
    If chkSelectAll.Value = 1 Then
        CheckBoxCombo1.SelectAll True
    Else
        CheckBoxCombo1.SelectAll False
    End If
    
    'CBCUpdate Property is restored causing
    'to fire CBCUpdateCompleted event as well
    CheckBoxCombo1.CBCUpdate = True
    
    'You can also do the same in the following way,
    'without any of the above coding in this event
    
    'Dim i As Long
    
    'For i = 0 To CheckBoxCombo1.ListCount - 1
    '    If chkSelectAll.Value = 1 Then
    '        CheckBoxCombo1.Selected(i) = True
    '    Else
    '        CheckBoxCombo1.Selected(i) = False
    '    End If
    'Next
    
End Sub

'This event fires when you select/unselect items from the list
Private Sub CheckBoxCombo1_ItemCheck(Item As Integer)

    'We can easily get the selected items of CheckBoxCombo1 with our delimiter
    txtSelectedText.Text = CheckBoxCombo1.SelItem
        
    'We can also get the selected ItemData values easily with delimiter
    txtSelectedItemData.Text = CheckBoxCombo1.SelItemData
        
    'We can easily get the selected indexes/item numbers too
    txtSelectedIndexes.Text = CheckBoxCombo1.SelIndex
        
    'Further just like a normal combobox, you can use any other custom method of you, such as
    'iterations (loops) to retrieve the selected items/itemdata/indexes as you wish
    
    'Get the selected item count
    lblSelectedCount.Caption = CheckBoxCombo1.SelCount
    
End Sub

'The CBCUpdateCompleted Event fires, when
'the CBCUpdate property is set to true
Private Sub CheckBoxCombo1_CBCUpdateCompleted()

    'Get the updated selection state
    txtSelectedText.Text = CheckBoxCombo1.SelItem
    txtSelectedItemData.Text = CheckBoxCombo1.SelItemData
    txtSelectedIndexes.Text = CheckBoxCombo1.SelIndex
    lblSelectedCount.Caption = CheckBoxCombo1.SelCount
    
End Sub

Private Sub chkEnable_Click()
    CheckBoxCombo1.Enabled = CBool(chkEnable.Value) 'Enable/disable the control
End Sub

Private Sub chkVisible_Click()
    CheckBoxCombo1.Visible = CBool(chkVisible.Value) 'Visible/Not visible
End Sub

Private Sub chkOnListSearch_Click()
    CheckBoxCombo1.OnListSearch = CBool(chkOnListSearch.Value) 'Enable/disable OnListSearch property
End Sub

Private Sub chkSelectAllRC_Click()
    CheckBoxCombo1.SelectAllOnRightClick = CBool(chkSelectAllRC.Value) 'Determine whether the right-click
    'on the list will select/unselect all items, a great feature offered by CheckBoxCombo control
End Sub

Private Sub optSort_Click(Index As Integer)

    CheckBoxCombo1.Sorted = Index 'Apply sorting in CheckBoxCombo1 dynamically,
    'a great feature offered by CheckBoxCombo
    
    If Index = 0 Then
        CheckBoxCombo1.Clear
        FillCountryList
    End If
    
    chkSelectAll.Value = 0
    
End Sub

Private Sub optBackColor_Click(Index As Integer)
    CheckBoxCombo1.BackColor = optBackColor(Index).BackColor 'Set BackColor
End Sub

Private Sub optForeColor_Click(Index As Integer)
    CheckBoxCombo1.ForeColor = optForeColor(Index).BackColor 'Set ForeColor
End Sub

Private Sub optFont_Click(Index As Integer)
    CheckBoxCombo1.Font = optFont(Index).Font 'Set Font
End Sub

Private Sub optLongestTextMode_Click(Index As Integer)
    CheckBoxCombo2.LongestTextDisplayMode = Index 'Set the Longest_Text_Display mode of CheckBoxCombo2 dynamically
End Sub

Private Sub txtDisplayItems_Change()

    If Not IsNumeric(txtDisplayItems.Text) Then MsgBox "Plese type a number": Exit Sub
    CheckBoxCombo1.ItemsToDisplay = Val(txtDisplayItems.Text) 'Set the number of items in display for CheckBoxCombo1
    'at runtime
    
End Sub

Private Sub txtDefaultText_Change()
    CheckBoxCombo1.DefaultText = txtDefaultText.Text 'Set default text at runtime
End Sub

Private Sub txtDelimiter_Change()
    CheckBoxCombo1.Delimiter = txtDelimiter.Text 'Set Delimiter at runtime
End Sub

'Add a set of items to the CheckBoxCombo1
Private Sub FillCountryList()
    
    'Load testing purpose...___________________
    
    'CheckBoxCombo1.CBCUpdate = False
    'Dim l As Long
    'For l = 0 To 499
    
    'CheckBoxCombo1.AddItem l, l + 1, , True
    
    'Next
    'CheckBoxCombo1.CBCUpdate = True
    'Exit Sub
    
    '__________________________________________

    Dim arrCountryList1(19) As String
    
    arrCountryList1(0) = "Sri Lanka": arrCountryList1(1) = "Dominica": _
    arrCountryList1(2) = "United Kingdom": arrCountryList1(3) = "Zambia": _
    arrCountryList1(4) = "Finland": arrCountryList1(5) = "Jamaica": _
    arrCountryList1(6) = "Japan": arrCountryList1(7) = "Czech Republic": _
    arrCountryList1(8) = "France": arrCountryList1(9) = "Philippines": _
    arrCountryList1(10) = "Denmark": arrCountryList1(11) = "Poland": _
    arrCountryList1(12) = "Colombia": arrCountryList1(13) = "Afghanistan": _
    arrCountryList1(14) = "United States": arrCountryList1(15) = "Yemen": _
    arrCountryList1(16) = "Greece": arrCountryList1(17) = "Hungary": _
    arrCountryList1(18) = "Brazil": arrCountryList1(19) = "Pakistan"
    
    Dim i As Integer
    
    For i = LBound(arrCountryList1) To UBound(arrCountryList1)
        'Add both Item and ItemData to our control
        CheckBoxCombo1.AddItem arrCountryList1(i), i + 1
        
        'If you want to select the items while adding them use as follows
        'CheckBoxCombo1.AddItem arrCountryList1(i), i + 1, , True
        
        
        '----You can also do the above as follows in two steps----
        
        'CheckBoxCombo1.AddItem arrCountryList1(i)
        'CheckBoxCombo1.Itemdata(i) = i + 1
        
        'To select the item while adding use as follows
        'CheckBoxCombo1.AddItem arrCountryList1(i), , , True
        'CheckBoxCombo1.Itemdata(i) = i + 1
    Next
    
End Sub

'Add a set of items to the CheckBoxCombo2
Private Sub FillItemList()
    
    With CheckBoxCombo2
        .AddItem "Item1"
        .AddItem "Item2 is the second item and the longest"
        .AddItem "Item3 is the third item"
        .AddItem "Item4 is the second longest in the list"
        .AddItem "This is item5"
        .AddItem "Item6 goes here"
        .AddItem "This is Item7 and the third longest"
        .AddItem "This goes as item8"
        .AddItem "Item9 is placed here"
        .AddItem "Item10 is the last in the list"
    End With
    
End Sub

'Demonstration specific stuff
Private Sub txtDisplayItems_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    lblInfo.Caption = "Number of items to show in the below CheckBoxCombo control, when its drop-down list is shown."
End Sub

Private Sub txtSelectedIndexes_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    lblInfo.Caption = "All the selected indexes/item numbers are dynamically displayed in this text box."
End Sub

Private Sub txtSelectedItemData_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    lblInfo.Caption = "Selected ItemData values are dynamically displayed here."
End Sub

Private Sub txtSelectedText_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    lblInfo.Caption = "All the selected items are dynamically displayed in this text box."
End Sub

Private Sub optSort_MouseMove(Index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)

    Select Case Index
        Case 0: lblInfo.Caption = "No sorting is applied for the below CheckBoxCombo control, when you click on this."
        Case 1: lblInfo.Caption = "The below CheckBoxCombo control is sorted alphabetically."
        Case 2: lblInfo.Caption = "You can sort the below CheckBoxCombo control in the inverse-alphabetical way."
    End Select
    
End Sub

Private Sub optLongestTextMode_MouseMove(Index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)

    Select Case Index
        Case 0: lblInfo.Caption = "No longest text display mode is applied for the CheckBoxCombo control here."
        Case 1: lblInfo.Caption = "When displaing the longest text, horizontal scroll bar is added to the list."
        Case 2: lblInfo.Caption = "When displaing the longest text, the list is automatically expanded."
    End Select
    
End Sub

Private Sub txtDefaultText_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    lblInfo.Caption = "Default text of the below CheckBoxCombo control. When no item is selected in the list, this text is shown. You can even keep this blank if you wish, but not recommended."
End Sub

Private Sub txtDelimiter_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    lblInfo.Caption = "The seperater for the multiple selected items of the CheckBoxCombo control below. Default is ','."
End Sub

Private Sub optBackColor_MouseMove(Index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)
    lblInfo.Caption = "You can set different colors as the BackColor of the below CheckBoxCombo control by clicking on these options."
End Sub

Private Sub optFont_MouseMove(Index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)
    lblInfo.Caption = "You can set different fonts of the below CheckBoxCombo control by clicking on these options."
End Sub

Private Sub optForeColor_MouseMove(Index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)
    lblInfo.Caption = "Different colors as the ForeColor of the below CheckBoxCombo control can be set by clicking on these options."
End Sub

Private Sub chkEnable_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    lblInfo.Caption = "Check/uncheck will enable/disable the below CheckBoxCombo control."
End Sub

Private Sub chkSelectAll_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    lblInfo.Caption = "Check/uncheck will select/unselect all items of the CheckBoxCombo control here."
End Sub

Private Sub chkSelectAllRC_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    lblInfo.Caption = "Check/uncheck will enable/disable whether the right-click on the drop-down list will select/unselect all items of the below CheckBoxCombo control."
End Sub

Private Sub chkVisible_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    lblInfo.Caption = "Check/uncheck will control the visibility of the below CheckBoxCombo control."
End Sub

Private Sub chkOnListSearch_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    lblInfo.Caption = "Check/uncheck will enable/disable the [OnListSearch] property of the below CheckBoxCombo control. This helps to search and select any item on the list."
End Sub

Private Sub cmdAdd_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    lblInfo.Caption = "Add a new item to the CheckBoxCombo control here."
End Sub

Private Sub cmdClear_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    lblInfo.Caption = "Clear this CheckBoxCombo control. This removes all the items form the list."
End Sub

Private Sub cmdSelectList_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    lblInfo.Caption = "Select item(s) in the list by the given index(es) or the item(s) itself."
End Sub

Private Sub cmdRemove_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    lblInfo.Caption = "Remove an item from the CheckBoxCombo control here."
End Sub

Private Sub cmdReset_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    lblInfo.Caption = "Revert all changes done by you at any stage so that you will have a fresh environment again."
End Sub
