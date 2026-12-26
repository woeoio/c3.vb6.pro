VERSION 5.00
Begin VB.UserControl ScrollCtl936 
   ClientHeight    =   3405
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
   Begin VB.Image Knob 
      Height          =   1200
      Left            =   0
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1200
   End
   Begin VB.Image Track 
      Height          =   1200
      Left            =   0
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1200
   End
   Begin VB.Image StretchOnly 
      Height          =   240
      Left            =   0
      Stretch         =   -1  'True
      Top             =   2520
      Width           =   600
   End
End
Attribute VB_Name = "ScrollCtl936"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Private Sub UserControl_Initialize()
    Set Knob.Picture = LoadPicture(App.Path & "\..\tests\b936_uc_design_image_stretch\red936.bmp")
    Set Track.Picture = LoadPicture(App.Path & "\..\tests\b936_uc_design_image_stretch\blue936.bmp")
End Sub

Public Function StretchOn() As Boolean
    StretchOn = StretchOnly.Stretch
End Function

Public Function KnobHwnd() As LongPtr
    KnobHwnd = Knob.hWnd
End Function

Public Function TrackHwnd() As LongPtr
    TrackHwnd = Track.hWnd
End Function