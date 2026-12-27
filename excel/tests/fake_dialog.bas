Attribute VB_Name = "modDialog"
Option Explicit
Public gConfirm As Boolean
Public gLast As String

Public Function Confirm(ByVal text As String) As Boolean
    gLast = text
    Confirm = gConfirm
End Function

Public Sub Notify(ByVal text As String, ByVal icon As Long)
    gLast = text
End Sub
