Attribute VB_Name = "modPlatform"
Option Explicit
' Windows に依存する処理だけを置く (テスト時はこのモジュールを差し替える)

' HTTPS で送信し、応答本文を返す。status に HTTP ステータスを入れる。
' XMLHTTP を使う理由: PC のプロキシ設定に従い、gzip 圧縮された応答も自動で展開される
' (WinHTTP / ServerXMLHTTP はどちらも自動では行わない)。
Public Function HttpSend(ByVal method As String, ByVal url As String, ByVal accessKey As String, _
                         ByVal body As String, ByRef status As Long) As String
    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP.6.0")
    http.Open method, url, False
    http.setRequestHeader "Authorization", "Bearer " & accessKey
    http.setRequestHeader "X-Snowflake-Authorization-Token-Type", "PROGRAMMATIC_ACCESS_TOKEN"
    http.setRequestHeader "Content-Type", "application/json"
    http.setRequestHeader "Accept", "application/json"
    http.setRequestHeader "User-Agent", "MasterMaintenanceTool/1.0"
    http.setRequestHeader "Cache-Control", "no-cache"
    http.setRequestHeader "If-Modified-Since", "Sat, 1 Jan 2000 00:00:00 GMT"   ' GET の結果をキャッシュさせない
    If method = "GET" Then http.send Else http.send body
    status = http.status
    HttpSend = http.responseText
End Function

' Windows のログオンユーザ名 (環境変数と違い、利用者が書き換えられない)
Public Function WindowsUser() As String
    WindowsUser = Trim$(CreateObject("WScript.Network").UserName)
End Function

Public Sub PauseSeconds(ByVal seconds As Long)
    Application.Wait Now + TimeSerial(0, 0, seconds)
End Sub

' アクセスキーの保存先 (利用者ごと。ブックには保存しない)
Public Function KeyFolder() As String
    Dim base As String
    base = Environ$("LOCALAPPDATA")
    If base = "" Then RaiseApp Msg("KEY_FOLDER")
    KeyFolder = base & "\MasterMaintenanceTool\"
End Function

' 保存先を選択する。取り消した場合は ""
Public Function PickSavePath(ByVal defaultName As String) As String
    Dim path As Variant
    path = Application.GetSaveAsFilename(defaultName, "Excel (*.xlsx),*.xlsx")
    If VarType(path) <> vbBoolean Then PickSavePath = CStr(path)
End Function

' アクセスキーのファイルを選択する。取り消した場合は ""
Public Function PickKeyFile() As String
    Dim path As Variant
    path = Application.GetOpenFilename("Text (*.txt),*.txt", , Msg("KEY_PICK"))
    If VarType(path) <> vbBoolean Then PickKeyFile = CStr(path)
End Function
