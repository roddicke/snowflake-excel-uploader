Attribute VB_Name = "modDb"
Option Explicit
' 置換更新と更新ログ (db.py と同じ処理)

Private Const CHUNK_ROWS As Long = 500
Private Const CHUNK_CHARS As Long = 300000      ' SQL 1 文の上限 1MB (UTF-8) を超えないようにする

' 後始末用。失敗しても処理を続け、元のエラーの詳細も残す
Private Sub TryRun(ByVal sql As String)
    Dim detail As String
    On Error Resume Next
    detail = gApiDetail
    RunSql sql
    gApiDetail = detail
End Sub

Public Function Scalar(ByVal sql As String) As String
    Dim result As Collection
    Set result = RunSql(sql)
    If result.Count = 0 Then Exit Function
    If Not IsNull(result(1)(1)) Then Scalar = CStr(result(1)(1))
End Function

Public Function CountRows(ByVal tableName As String) As Long
    CountRows = CLng(Scalar("SELECT COUNT(*) FROM " & tableName))
End Function

' アクセスキーの有効期限を Snowflake から取得し、設定シートに書く (docs/admin_setup.md の手順 4)。
' 取得できない場合は空欄にし、手入力の KEY_EXPIRY を使う。更新などの処理は止めない
Public Function RefreshKeyExpiry() As Boolean
    Dim s As String, expiry As Date, detail As String
    detail = gApiDetail
    On Error GoTo Failed
    s = Scalar("CALL " & SchemaPath() & ".MASTER_TOOL_KEY_EXPIRY()")
    If Not (s Like "####-##-##") Then RaiseApp Msg("BAD_RESPONSE")
    expiry = DateSerial(CInt(Left$(s, 4)), CInt(Mid$(s, 6, 2)), CInt(Right$(s, 2)))
    SettingCell("KEY_EXPIRY_AUTO").Value = expiry
    gApiDetail = detail
    RefreshKeyExpiry = True
    Exit Function
Failed:
    SettingCell("KEY_EXPIRY_AUTO").ClearContents
End Function

' 識別子をダブルクォートで囲む
Private Function Q(ByVal ident As String) As String
    Q = """" & Replace(ident, """", """""") & """"
End Function

' 共通システム項目 (config.py の SYSTEM_COLUMNS)
' SYSTEM_YMD / SYSTEM_HMS: 更新時の日本時間、IF_JSHN_YMD / SHORI_TAISHO_YMD: 前日、DATA_SOURCE_ID: 'RQA'
Private Function SystemColumns() As String
    SystemColumns = """IF_JSHN_YMD"", ""SHORI_TAISHO_YMD"", ""SYSTEM_YMD"", ""SYSTEM_HMS"", ""DATA_SOURCE_ID"""
End Function

Private Function SystemValues() As String
    Dim nowJst As String, yesterday As String
    nowJst = "CONVERT_TIMEZONE('Asia/Tokyo', CURRENT_TIMESTAMP())"
    yesterday = "TO_NUMBER(TO_CHAR(DATEADD(day, -1, " & nowJst & "), 'YYYYMMDD'))"
    SystemValues = yesterday & ", " & yesterday & ", " & _
                   "TO_NUMBER(TO_CHAR(" & nowJst & ", 'YYYYMMDD')), " & _
                   "TO_NUMBER(TO_CHAR(" & nowJst & ", 'HH24MISS')), 'RQA'"
End Function

' テーブル全体を置換し、更新ログを登録する。成功時は登録件数を返す。
' 1. 作業表に分割して書き込む (要求ごとにセッションが変わるため一時テーブルは使えない)
' 2. 1 回の要求で BEGIN → DELETE → INSERT ... SELECT → 件数確認 → ログ登録 → COMMIT
'    COMMIT 前に失敗した場合はセッション終了時に取り消され、元のデータは削除されない。
Public Function ReplaceTable(ByVal code As String, cols() As ColumnDef, ByVal nCols As Long, _
                             values() As String, ByVal nRows As Long, _
                             ByVal fileName As String, ByVal comment As String) As Long
    Dim target As String, workName As String, work As String, names As String, defs As String, exprs As String
    Dim script(1 To 6) As String, loginUser As String, winUser As String, k As Long
    Dim committing As Boolean, errNo As Long, errText As String

    target = MasterTable(code)
    Randomize
    workName = "TMP_" & code & "_" & Format$(Now, "yyyymmddhhnnss") & "_" & Right$("0000000" & Hex$(CLng(Rnd * 2000000000#)), 8)
    work = SchemaPath() & "." & Q(workName)
    For k = 1 To nCols
        names = names & IIf(k = 1, "", ", ") & Q(cols(k).DbName)
        defs = defs & IIf(k = 1, "", ", ") & Q(cols(k).DbName) & " VARCHAR"
        exprs = exprs & IIf(k = 1, "", ", ") & "COALESCE(" & Q(cols(k).DbName) & ", '')"
    Next k

    On Error GoTo Failed
    winUser = WindowsUser()
    If winUser = "" Then RaiseApp Msg("NO_WINDOWS_USER")
    loginUser = Scalar("SELECT CURRENT_USER()")
    RunSql "CREATE TRANSIENT TABLE " & work & " (" & defs & ") DATA_RETENTION_TIME_IN_DAYS = 0"
    InsertRows work, names, nCols, values, nRows

    script(1) = "BEGIN TRANSACTION"
    script(2) = "DELETE FROM " & target
    script(3) = "INSERT INTO " & target & " (" & names & ", " & SystemColumns() & ")" & vbLf & _
                "SELECT " & exprs & ", " & SystemValues() & vbLf & "FROM " & work
    ' 件数が違えば 0 除算エラーになり、COMMIT まで進まない
    script(4) = "SELECT 1 / IFF((SELECT COUNT(*) FROM " & target & ") = " & nRows & ", 1, 0)"
    script(5) = LogInsertSql(target, fileName, nRows, loginUser, winUser, script(2) & ";" & vbLf & script(3) & ";", comment)
    script(6) = "COMMIT"
    committing = True
    RunScript script
    committing = False

    TryRun "DROP TABLE IF EXISTS " & work
    ReplaceTable = nRows
    Exit Function
Failed:
    errNo = Err.Number
    errText = Err.Description
    If committing And errNo <> ERR_REJECTED Then
        ' 応答を受け取れなかった。更新ログに登録されていれば確定している
        If IsLogged(workName) Then
            TryRun "DROP TABLE IF EXISTS " & work
            ReplaceTable = nRows
            Exit Function
        End If
        Err.Raise errNo, "Commit", Msg("COMMIT_UNKNOWN", errText)
    End If
    TryRun "DROP TABLE IF EXISTS " & work
    Err.Raise errNo, "ReplaceTable", errText
End Function

' 更新ログの SQL に作業表の名前 (毎回異なる) が残っているか
Private Function IsLogged(ByVal workName As String) As Boolean
    Dim detail As String
    On Error Resume Next
    detail = gApiDetail
    IsLogged = (Scalar("SELECT COUNT(*) FROM " & RequiredSetting("LOG_TABLE") & _
                       " WHERE CONTAINS(SQL_STATEMENT, " & SqlText(workName) & ")") = "1")
    gApiDetail = detail
End Function

Private Sub InsertRows(ByVal work As String, ByVal names As String, ByVal nCols As Long, _
                       values() As String, ByVal nRows As Long)
    Dim lines() As String, items() As String, r As Long, k As Long, n As Long, chars As Long
    ReDim items(1 To nCols)
    ReDim lines(1 To CHUNK_ROWS)
    For r = 1 To nRows
        For k = 1 To nCols
            items(k) = SqlText(values(r, k))
        Next k
        n = n + 1
        lines(n) = "(" & Join(items, ", ") & ")"
        chars = chars + Len(lines(n))
        If n = CHUNK_ROWS Or chars > CHUNK_CHARS Or r = nRows Then
            ReDim Preserve lines(1 To n)
            RunSql "INSERT INTO " & work & " (" & names & ") VALUES" & vbLf & Join(lines, "," & vbLf)
            ReDim lines(1 To CHUNK_ROWS)
            n = 0
            chars = 0
        End If
    Next r
End Sub

' アクセスキーは共用のため、操作者は Windows のユーザ名で記録する (EMP_USER_ID)。
' 社員表の ID と一致する場合は氏名と部門も登録する
Private Function LogInsertSql(ByVal target As String, ByVal fileName As String, ByVal nRows As Long, _
                              ByVal loginUser As String, ByVal windowsUser As String, _
                              ByVal sqlUsed As String, ByVal comment As String) As String
    LogInsertSql = "INSERT INTO " & RequiredSetting("LOG_TABLE") & _
        " (TARGET_TABLE, FILE_NAME, ROW_COUNT, SF_LOGIN_USER," & _
        " EMP_USER_ID, EMP_NAME, EMP_DEPARTMENT, SQL_STATEMENT, REGISTERED_AT, USER_COMMENT)" & vbLf & _
        "SELECT " & SqlText(target) & ", " & SqlText(fileName) & ", " & nRows & ", " & SqlText(loginUser) & "," & _
        " d.WINDOWS_USER, e.SEI_NAME_JP, e.BUTEN_MEI, " & SqlText(sqlUsed) & ", CURRENT_TIMESTAMP(), " & _
        SqlText(comment) & vbLf & _
        "FROM (SELECT " & SqlText(windowsUser) & " AS WINDOWS_USER) d" & vbLf & _
        "LEFT JOIN " & EMPLOYEE_TABLE & " e ON UPPER(TRIM(TO_VARCHAR(e.ACCOUNT_ID))) = UPPER(d.WINDOWS_USER)" & vbLf & _
        "QUALIFY ROW_NUMBER() OVER (ORDER BY e.ACCOUNT_ID) = 1"
End Function

' 更新履歴 (登録日は日本時間)。新しい順
Public Function LogSelectSql(ByVal dateFrom As Date, ByVal dateTo As Date, ByVal code As String) As String
    Dim jst As String
    jst = "CONVERT_TIMEZONE('Asia/Tokyo', REGISTERED_AT)"
    LogSelectSql = "SELECT LOG_ID, TARGET_TABLE, FILE_NAME, ROW_COUNT, SF_LOGIN_USER, EMP_USER_ID, EMP_NAME," & _
        " EMP_DEPARTMENT, SQL_STATEMENT, TO_CHAR(" & jst & ", 'YYYY/MM/DD HH24:MI:SS') AS REGISTERED_AT_JST," & _
        " USER_COMMENT" & vbLf & "FROM " & RequiredSetting("LOG_TABLE") & vbLf & _
        "WHERE TO_DATE(" & jst & ") BETWEEN TO_DATE('" & IsoDate(dateFrom) & "') AND TO_DATE('" & IsoDate(dateTo) & "')"
    If code <> "" Then LogSelectSql = LogSelectSql & " AND TARGET_TABLE = " & SqlText(MasterTable(code))
    LogSelectSql = LogSelectSql & vbLf & "ORDER BY REGISTERED_AT DESC"
End Function

Private Function IsoDate(ByVal d As Date) As String
    IsoDate = Format$(Year(d), "0000") & "-" & Format$(Month(d), "00") & "-" & Format$(Day(d), "00")
End Function

' 画面表示用のエラーメッセージ。社員表の名前 (DB・スキーマを含む) を伏せ字にする
Public Function SafeError(ByVal text As String) As String
    Dim p As Long, first As Long, last As Long
    p = InStr(1, UCase$(text), HIDDEN_TABLE)
    Do While p > 0
        first = p
        Do While first > 1
            If Not IsIdentChar(Mid$(text, first - 1, 1)) Then Exit Do
            first = first - 1
        Loop
        last = p + Len(HIDDEN_TABLE)
        If Mid$(text, last, 1) = """" Then last = last + 1
        text = Left$(text, first - 1) & "***" & Mid$(text, last)
        p = InStr(first + 3, UCase$(text), HIDDEN_TABLE)
    Loop
    SafeError = text
End Function

Private Function IsIdentChar(ByVal ch As String) As Boolean
    IsIdentChar = IsCodeText(ch) And ch <> "-" Or ch = "." Or ch = """" Or ch = "$"
End Function
