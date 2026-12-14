VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "B638User"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private mThing As New B638Thing

Public Sub Run()
    ' 398: As New field read as a bare identifier inside its own class
    With mThing
        .X = 33
        Debug.Print "B638D=[" & .X & "]"
    End With
End Sub
