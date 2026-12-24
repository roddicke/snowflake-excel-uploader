Attribute VB_Name = "modConnection"
Option Explicit
' ADO の生成だけを行う (テスト時はこのモジュールを差し替える)

Public Function NewConnection() As Object
    Set NewConnection = CreateObject("ADODB.Connection")
End Function

Public Function AskPassword(ByVal userName As String) As String
    AskPassword = InputBox(Msg("PASSWORD_PROMPT", userName), Msg("APP_TITLE"))
End Function
