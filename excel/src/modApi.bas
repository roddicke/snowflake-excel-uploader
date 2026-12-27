Attribute VB_Name = "modApi"
Option Explicit
' Snowflake SQL API (REST) の呼び出し。
' 1 回の要求が 1 セッションになるため、トランザクションは RunScript で 1 回にまとめて送る。

Public Const ERR_REJECTED As Long = -2147220503     ' 実行されなかった、または実行エラー (確定していない)
Public Const ERR_UNKNOWN As Long = -2147220502      ' 通信が途切れた等、結果が分からない

Private Const STATEMENT_TIMEOUT As Long = 600       ' 秒
Private Const MAX_POLLS As Long = 330               ' 2 秒おき。STATEMENT_TIMEOUT より少し長く待つ

' 直近のエラーの詳細 (管理者向け。社員表の名前は伏せ字)
Public gApiDetail As String

' 1 文を実行し、結果の行 (値の Collection) の Collection を返す
Public Function RunSql(ByVal sql As String) As Collection
    Dim root As Collection, result As Collection, part As Collection, partRows As Collection
    Dim handle As String, i As Long, row As Variant
    Set root = Submit(sql, 1)
    handle = JsonText(root, "statementHandle")
    Set result = JsonChild(root, "data")
    If result Is Nothing Then Set result = New Collection
    For i = 1 To PartitionCount(root) - 1            ' 0 番目は最初の応答に含まれる
        Set part = Fetch(handle & "?partition=" & i)
        Set partRows = JsonChild(part, "data")
        If partRows Is Nothing Then Set partRows = part
        For Each row In partRows
            result.Add row
        Next row
    Next i
    Set RunSql = result
End Function

' 複数の文を 1 つのセッションで順に実行する。途中で失敗すると残りは実行されない
Public Sub RunScript(statements() As String)
    Dim root As Collection
    Set root = Submit(Join(statements, ";" & vbLf), UBound(statements) - LBound(statements) + 1)
End Sub

Private Function PartitionCount(ByVal root As Collection) As Long
    Dim meta As Collection, parts As Collection
    Set meta = JsonChild(root, "resultSetMetaData")
    If meta Is Nothing Then Exit Function
    Set parts = JsonChild(meta, "partitionInfo")
    If Not parts Is Nothing Then PartitionCount = parts.Count
End Function

Private Function Submit(ByVal sql As String, ByVal statementCount As Long) As Collection
    Dim status As Long, text As String
    gApiDetail = ""
    text = Send("POST", "", RequestBody(sql, statementCount), status)
    If status = 202 Then
        ' 45 秒以内に終わらなかった。終わるまで状態を確認する
        Set Submit = Fetch(JsonText(Parse(text), "statementHandle"))
    ElseIf status = 200 Then
        Set Submit = Parse(text)
    ElseIf status >= 400 And status < 500 And status <> 408 Then
        RaiseApi ERR_REJECTED, status, text
    Else
        RaiseApi ERR_UNKNOWN, status, text
    End If
End Function

' 実行中の文の結果、または結果の続きを取得する。
' 実行自体は受け付けられているため、422 (実行エラー) 以外の失敗は「結果が分からない」とする
Private Function Fetch(ByVal target As String) As Collection
    Dim status As Long, text As String, i As Long
    For i = 1 To MAX_POLLS
        text = Send("GET", "/" & target, "", status)
        Select Case status
            Case 200
                Set Fetch = Parse(text)
                Exit Function
            Case 202, 429
                PauseSeconds 2
            Case 422
                RaiseApi ERR_REJECTED, status, text
            Case Else
                RaiseApi ERR_UNKNOWN, status, text
        End Select
    Next i
    RaiseApi ERR_UNKNOWN, status, text
End Function

Private Function Send(ByVal method As String, ByVal target As String, ByVal body As String, _
                      ByRef status As Long) As String
    Dim url As String, key As String
    url = "https://" & ServerHost() & "/api/v2/statements" & target
    key = AccessKey()
    On Error GoTo Failed
    Send = HttpSend(method, url, key, body, status)
    Exit Function
Failed:
    gApiDetail = SafeError(Err.Description)
    Err.Raise ERR_UNKNOWN, "MasterTool", Msg("NETWORK_ERROR")
End Function

Private Function Parse(ByVal text As String) As Collection
    On Error GoTo Failed
    Set Parse = ParseJson(text)
    Exit Function
Failed:
    Err.Raise ERR_UNKNOWN, "MasterTool", Msg("BAD_RESPONSE")
End Function

Private Function RequestBody(ByVal sql As String, ByVal statementCount As Long) As String
    Dim s As String
    s = "{""statement"":" & JsonString(sql) & ",""timeout"":" & STATEMENT_TIMEOUT & _
        ",""database"":" & JsonString(RequiredSetting("DATABASE")) & _
        ",""schema"":" & JsonString(RequiredSetting("SCHEMA"))
    If Setting("WAREHOUSE") <> "" Then s = s & ",""warehouse"":" & JsonString(Setting("WAREHOUSE"))
    If Setting("ROLE") <> "" Then s = s & ",""role"":" & JsonString(Setting("ROLE"))
    If statementCount > 1 Then s = s & ",""parameters"":{""MULTI_STATEMENT_COUNT"":""" & statementCount & """}"
    RequestBody = s & "}"
End Function

' アクセスキーを別のサーバに送らないよう、Snowflake のホスト名だけを許可する
Private Function ServerHost() As String
    Dim s As String
    s = LCase$(RequiredSetting("SERVER"))
    If Left$(s, 8) = "https://" Then s = Mid$(s, 9)
    If Right$(s, 1) = "/" Then s = Left$(s, Len(s) - 1)
    s = Replace(s, "_", "-")                         ' URL ではアカウント名の _ を - にする
    If Not (s Like "*.snowflakecomputing.com" Or s Like "*.snowflakecomputing.cn") _
       Or InStr(1, s, "/") > 0 Or InStr(1, s, "@") > 0 Or InStr(1, s, "?") > 0 Or InStr(1, s, "#") > 0 Then
        RaiseApp Msg("SERVER_INVALID")
    End If
    ServerHost = s
End Function

' 画面には簡単な文言と番号だけを出し、詳細は ApiDetail に残す
Private Sub RaiseApi(ByVal errNo As Long, ByVal status As Long, ByVal text As String)
    Dim root As Collection, code As String, message As String
    On Error Resume Next
    Set root = ParseJson(text)
    If Not root Is Nothing Then
        code = JsonText(root, "code")
        message = JsonText(root, "message")
    End If
    On Error GoTo 0
    gApiDetail = SafeError("HTTP " & status & " / " & code & " / " & message)
    Select Case status
        Case 401
            message = Msg("KEY_REJECTED")
        Case 403
            message = Msg("ACCESS_REFUSED")
        Case Else
            message = Msg(IIf(code = "100051", "COUNT_MISMATCH", "API_ERROR"), IIf(code = "", "HTTP " & status, code))
    End Select
    Err.Raise errNo, "MasterTool", message
End Sub
