VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsStringBuilder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' clsStringBuilder
' Fast O(n) string accumulator for VBA using a growing chunk array and Join().
' Avoids O(n^2) reallocation overhead when converting large DOCX files.
' =============================================================================

Private mBuffer() As String
Private mCount As Long
Private mCapacity As Long
Private mLength As Long

Private Sub Class_Initialize()
    mCapacity = 64
    ReDim mBuffer(0 To mCapacity - 1) As String
    mCount = 0
    mLength = 0
End Sub

Public Sub Append(ByVal text As String)
    If Len(text) = 0 Then Exit Sub
    If mCount >= mCapacity Then
        mCapacity = mCapacity * 2
        ReDim Preserve mBuffer(0 To mCapacity - 1) As String
    End If
    mBuffer(mCount) = text
    mCount = mCount + 1
    mLength = mLength + Len(text)
End Sub

Public Sub AppendLine(Optional ByVal text As String = "")
    If Len(text) > 0 Then
        Append text
    End If
    Append vbLf
End Sub

Public Sub Clear()
    mCapacity = 64
    ReDim mBuffer(0 To mCapacity - 1) As String
    mCount = 0
    mLength = 0
End Sub

Public Property Get Length() As Long
    Length = mLength
End Property

Public Function ToText() As String
    Dim result() As String
    Dim i As Long

    If mCount = 0 Then
        ToText = ""
        Exit Function
    End If

    If mCount = 1 Then
        ToText = mBuffer(0)
        Exit Function
    End If

    ReDim result(0 To mCount - 1) As String
    For i = 0 To mCount - 1
        result(i) = mBuffer(i)
    Next i
    ToText = Join(result, "")
End Function
