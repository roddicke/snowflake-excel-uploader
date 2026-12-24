Attribute VB_Name = "modConnection"
Option Explicit
' テスト用: 実行された SQL を記録する偽の接続
Public gSql As String
Public gFailOn As String
Public gRows As Long
Public gConnString As String

Public Function NewConnection() As Object
    Set NewConnection = New FakeConnection
End Function

Public Function AskPassword(ByVal userName As String) As String
    AskPassword = "p}w"
End Function
