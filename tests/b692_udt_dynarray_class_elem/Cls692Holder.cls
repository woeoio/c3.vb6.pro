VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Cls692Holder"
Option Explicit

' Mirror of PhotoDemon pdSpriteSheet.cls:
'   Private Type ImgCacheEntry
'       imgSpriteSheets() As pdDIB      ' dynamic array of a project class
'   End Type
'   Private m_ImageCache() As ImgCacheEntry
'   With m_ImageCache(0)
'       .imgSpriteSheets(0).CreateFromExistingDIB srcDIB    ' Friend method!
'   End With
Private Type CacheEntry
    numSheets As Long
    items() As Cls692Item
End Type

Private m_Cache() As CacheEntry

Public Sub Init()
    ReDim m_Cache(0 To 0) As CacheEntry
    With m_Cache(0)
        .numSheets = 1
        ReDim .items(0 To 0) As Cls692Item
        Set .items(0) = New Cls692Item
        ' Must be early-bound: receiver .items(0) is a Cls692Item instance.
        .items(0).SetValue 41
    End With
End Sub

Public Function ReadBack() As Long
    ' Non-With shape: m_Cache(0).items(0).GetValue()
    ReadBack = m_Cache(0).items(0).GetValue()
End Function
