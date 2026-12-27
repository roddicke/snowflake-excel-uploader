Attribute VB_Name = "modPlatform"
Option Explicit
' テスト用: HTTP 要求を記録し、決まった応答を返す
Public gHttp As String          ' method / url / key / body を Chr(31)、要求を Chr(30) で区切る
Public gFailOn As String        ' この文字列を含む要求を失敗させる
Public gFailStatus As Long      ' 0 = 通信エラー
Public gFailBody As String
Public gExpiry As String        ' 有効期限のプロシージャの結果。空ならエラー
Public gLogged As String
Public gFolder As String
Public gKeyFile As String
Public gPending As Long         ' 残り何回 202 を返すか

Public Function HttpSend(ByVal method As String, ByVal url As String, ByVal accessKey As String, _
                         ByVal body As String, ByRef status As Long) As String
    gHttp = gHttp & method & Chr$(31) & url & Chr$(31) & accessKey & Chr$(31) & body & Chr$(30)
    If gFailOn <> "" Then
        If InStr(1, body & url, gFailOn) > 0 Then
            If gFailStatus = 0 Then Err.Raise 1001, "http", "timeout NSDWH.PUBLIC.OP1AT002"
            status = gFailStatus
            HttpSend = gFailBody
            Exit Function
        End If
    End If
    status = 200
    If InStr(1, body, "MULTI_STATEMENT_COUNT") > 0 And gPending > 0 Then
        status = 202
        HttpSend = "{""code"":""333334"",""statementHandle"":""h-multi""}"
    ElseIf InStr(1, url, "/h-multi") > 0 Then
        gPending = gPending - 1
        If gPending > 0 Then status = 202
        HttpSend = "{""statementHandle"":""h-multi"",""statementHandles"":[""a"",""b""]}"
    ElseIf InStr(1, url, "?partition=1") > 0 Then
        HttpSend = "{""data"":[" & LogRow("second") & "]}"
    ElseIf InStr(1, body, "SELECT LOG_ID") > 0 Then
        HttpSend = "{""resultSetMetaData"":{""numRows"":2,""partitionInfo"":[{""rowCount"":1},{""rowCount"":1}]}," & _
                   " ""statementHandle"" : ""h-log"", ""data"":[" & LogRow("first") & "]}"
    ElseIf InStr(1, body, "MASTER_TOOL_KEY_EXPIRY") > 0 Then
        If gExpiry = "" Then status = 422
        HttpSend = IIf(gExpiry = "", "{""code"":""002140"",""message"":""Unknown function""}", OneValue(gExpiry))
    ElseIf InStr(1, body, "WHERE CONTAINS") > 0 Then
        HttpSend = OneValue(gLogged)
    ElseIf InStr(1, body, "SELECT COUNT(*)") > 0 Then
        HttpSend = OneValue("7")
    Else
        HttpSend = OneValue("TARO")
    End If
End Function

Private Function OneValue(ByVal v As String) As String
    OneValue = "{""resultSetMetaData"":{""partitionInfo"":[{""rowCount"":1}]},""data"":[[""" & v & """]],""statementHandle"":""h""}"
End Function

Private Function LogRow(ByVal first As String) As String
    LogRow = "[""" & first & """,""T"",""\u3010x\u3011.xlsx"",""1468"",""TARO"",null,null,null," & _
             """a\nb \""q\"" c\\d"",""2026/12/27 10:00:00"",""=1+1""]"
End Function

Public Function WindowsUser() As String
    WindowsUser = "z385599k"
End Function

Public Sub PauseSeconds(ByVal seconds As Long)
End Sub

Public Function KeyFolder() As String
    KeyFolder = gFolder
End Function

Public Function PickSavePath(ByVal defaultName As String) As String
    PickSavePath = gFolder & defaultName
End Function

Public Function PickKeyFile() As String
    PickKeyFile = gKeyFile
End Function
