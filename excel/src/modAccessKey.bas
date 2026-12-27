Attribute VB_Name = "modAccessKey"
Option Explicit
' アクセスキー (Snowflake の programmatic access token) の登録と読み込み。
' キーは利用者の PC (KeyFolder) だけに置き、ブック・メッセージ・ログには書かない。

Private Const MIN_LENGTH As Long = 20

Private Function KeyPath() As String
    KeyPath = KeyFolder() & EnvName() & ".key"
End Function

' 登録済みのキー。未登録なら登録してもらう
Public Function AccessKey() As String
    If Dir(KeyPath()) = "" Then
        Notify Msg("KEY_FIRST"), vbInformation
        If Not RegisterKey() Then RaiseApp Msg("KEY_NONE")
    End If
    AccessKey = ReadKey(KeyPath())
    If Len(AccessKey) < MIN_LENGTH Then RaiseApp Msg("KEY_BAD")
End Function

' [アクセスキー登録]
Public Sub RegisterAccessKey()
    On Error GoTo Failed
    If RegisterKey() Then Notify Msg("KEY_SAVED"), vbInformation
    Exit Sub
Failed:
    Notify SafeError(Err.Description), vbExclamation
End Sub

Private Function RegisterKey() As Boolean
    Dim source As String, key As String, f As Integer
    source = PickKeyFile()
    If source = "" Then Exit Function
    key = ReadKey(source)
    If Len(key) < MIN_LENGTH Then RaiseApp Msg("KEY_BAD")
    If Dir(KeyFolder(), vbDirectory) = "" Then MkDir Left$(KeyFolder(), Len(KeyFolder()) - 1)
    f = FreeFile
    Open KeyPath() For Output As #f
    Print #f, key
    Close #f
    RegisterKey = True
End Function

' 改行・空白・BOM を除いた ASCII 文字だけを読み取る
Private Function ReadKey(ByVal path As String) As String
    Dim f As Integer, textLine As String, i As Long, c As Long, s As String
    f = FreeFile
    Open path For Input As #f
    Do While Not EOF(f)
        Line Input #f, textLine
        For i = 1 To Len(textLine)
            c = CodeOf(Mid$(textLine, i, 1))
            If c > 32 And c < 127 Then s = s & Mid$(textLine, i, 1)
        Next i
    Loop
    Close #f
    ReadKey = s
End Function
