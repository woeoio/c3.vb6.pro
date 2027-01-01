VERSION 5.00
Begin VB.UserControl UcAsyncProbe 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   600
   ScaleHeight     =   40
   ScaleWidth      =   40
End
Attribute VB_Name = "UcAsyncProbe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Event Failed()
Event Succeeded()

Private m_Failed As Boolean
Private m_FailDups As Long

Public Sub StartFail()
    m_Failed = False
    UserControl.AsyncRead "C:\__c3_b983_missing__\nope.gif", vbAsyncTypeByteArray, "FailProbe", vbAsyncReadGetFromCacheIfNetFail
End Sub

Public Sub StartOk(ByVal path As String)
    m_Failed = False
    UserControl.AsyncRead path, vbAsyncTypeByteArray, "OkProbe", vbAsyncReadGetFromCacheIfNetFail
End Sub

Public Function FailDupCount() As Long
    FailDupCount = m_FailDups
End Function

Private Sub UserControl_AsyncReadProgress(AsyncProp As AsyncProperty)
    Dim st As Long
    Dim br As Long
    st = AsyncProp.StatusCode
    If st = vbAsyncStatusCodeError Then
        CancelAsyncRead AsyncProp.PropertyName
        br = AsyncProp.BytesRead
        Debug.Print "B983-FAIL-CODE=" & CStr(st)
        Debug.Print "B983-FAIL-BYTESREAD=" & CStr(br)
        m_Failed = True
        RaiseEvent Failed
    Else
        Debug.Print "B983-PROGRESS-CODE=" & CStr(st)
    End If
End Sub

Private Sub UserControl_AsyncReadComplete(AsyncProp As AsyncProperty)
    If m_Failed Then
        m_FailDups = m_FailDups + 1
        Debug.Print "B983-DUP-COMPLETE"
    Else
        Dim v As Variant
        Dim okArr As Long
        Dim br As Long
        v = AsyncProp.Value
        br = AsyncProp.BytesRead
        If IsArray(v) Then okArr = 1 Else okArr = 0
        Debug.Print "B983-OK-BYTES=" & CStr(br)
        Debug.Print "B983-OK-ISARRAY=" & CStr(okArr)
        RaiseEvent Succeeded
    End If
End Sub