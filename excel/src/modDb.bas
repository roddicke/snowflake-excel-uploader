Attribute VB_Name = "modDb"
Option Explicit
' Snowflake への接続、置換更新、更新ログ (db.py と同じ処理)

Private Const CHUNK_ROWS As Long = 500
Private Const EXEC_NO_RECORDS As Long = 129     ' adCmdText + adExecuteNoRecords
Private Const COMMAND_TIMEOUT As Long = 600     ' 秒
Private Const LOGIN_TIMEOUT As Long = 180       ' 秒 (ブラウザ認証の時間を含む)

' 設定シートの接続情報で接続する
Public Function Connect() As Object
    Dim cn As Object, s As String, dsn As String, user As String, auth As String, pwd As String
    dsn = Setting("DSN")
    auth = LCase$(Setting("AUTHENTICATOR"))
    user = Setting("UID")
    If dsn <> "" Then
        s = "DSN=" & dsn & ";"
    Else
        s = "Driver={" & RequiredSetting("DRIVER") & "};Server=" & RequiredSetting("SERVER") & ";"
        user = RequiredSetting("UID")
    End If
    If user <> "" Then s = s & "uid=" & user & ";"
    If auth <> "" Then s = s & "authenticator=" & auth & ";"
    s = s & "Database=" & RequiredSetting("DATABASE") & ";Schema=" & RequiredSetting("SCHEMA") & ";"
    If Setting("WAREHOUSE") <> "" Then s = s & "Warehouse=" & Setting("WAREHOUSE") & ";"
    If Setting("ROLE") <> "" Then s = s & "Role=" & Setting("ROLE") & ";"
    If auth = "snowflake" Or auth = "username_password_mfa" Then
        ' パスワードは保存せず、接続のたびに入力してもらう
        pwd = AskPassword(user)
        If pwd = "" Then RaiseApp Msg("PASSWORD_EMPTY")
        s = s & "pwd={" & Replace(pwd, "}", "}}") & "};"
    End If

    Set cn = NewConnection()
    cn.ConnectionTimeout = LOGIN_TIMEOUT
    cn.CommandTimeout = COMMAND_TIMEOUT
    cn.Open s
    Set Connect = cn
End Function

Public Sub Disconnect(ByVal cn As Object)
    On Error Resume Next
    If Not cn Is Nothing Then cn.Close
End Sub

Private Sub Exec(ByVal cn As Object, ByVal sql As String)
    cn.Execute sql, , EXEC_NO_RECORDS
End Sub

' 後始末用。失敗しても処理を続ける
Private Sub TryExec(ByVal cn As Object, ByVal sql As String)
    On Error Resume Next
    cn.Execute sql, , EXEC_NO_RECORDS
End Sub

Public Function Scalar(ByVal cn As Object, ByVal sql As String) As String
    Dim rs As Object
    Set rs = cn.Execute(sql)
    If Not rs.EOF Then
        If Not IsNull(rs.Fields(0).Value) Then Scalar = CStr(rs.Fields(0).Value)
    End If
    rs.Close
End Function

Public Function CountRows(ByVal cn As Object, ByVal tableName As String) As Long
    CountRows = CLng(Scalar(cn, "SELECT COUNT(*) FROM " & tableName))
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
' 1. 一時テーブル (セッション終了時に自動削除) に書き込む
' 2. 同一トランザクション内で DELETE → INSERT ... SELECT → 件数確認 → ログ登録
'    COMMIT 前に失敗した場合は ROLLBACK し、元のデータは削除されない。
Public Function ReplaceTable(ByVal cn As Object, ByVal code As String, cols() As ColumnDef, ByVal nCols As Long, _
                             values() As String, ByVal nRows As Long, _
                             ByVal fileName As String, ByVal comment As String) As Long
    Dim target As String, temp As String, names As String, defs As String, exprs As String
    Dim deleteSql As String, insertSql As String, loginUser As String
    Dim k As Long, committing As Boolean, errNo As Long, errText As String

    target = MasterTable(code)
    Randomize
    temp = SchemaPath() & "." & Q("TMP_" & code & "_" & Right$("0000000" & Hex$(CLng(Rnd * 2000000000#)), 8))
    For k = 1 To nCols
        names = names & IIf(k = 1, "", ", ") & Q(cols(k).DbName)
        defs = defs & IIf(k = 1, "", ", ") & Q(cols(k).DbName) & " VARCHAR"
        exprs = exprs & IIf(k = 1, "", ", ") & "COALESCE(" & Q(cols(k).DbName) & ", '')"
    Next k
    deleteSql = "DELETE FROM " & target
    insertSql = "INSERT INTO " & target & " (" & names & ", " & SystemColumns() & ")" & vbLf & _
                "SELECT " & exprs & ", " & SystemValues() & vbLf & "FROM " & temp

    loginUser = Scalar(cn, "SELECT CURRENT_USER()")
    Exec cn, "CREATE TEMPORARY TABLE " & temp & " (" & defs & ")"
    InsertRows cn, temp, names, nCols, values, nRows

    On Error GoTo Failed
    Exec cn, "BEGIN"
    Exec cn, deleteSql
    Exec cn, insertSql
    If CountRows(cn, target) <> nRows Then RaiseApp Msg("COUNT_MISMATCH")
    Exec cn, LogInsertSql(target, fileName, nRows, loginUser, deleteSql & ";" & vbLf & insertSql & ";", comment)
    committing = True
    Exec cn, "COMMIT"
    On Error GoTo 0

    TryExec cn, "DROP TABLE IF EXISTS " & temp
    ReplaceTable = nRows
    Exit Function
Failed:
    errNo = Err.Number
    errText = Err.Description
    TryExec cn, "ROLLBACK"
    TryExec cn, "DROP TABLE IF EXISTS " & temp
    If committing Then errText = Msg("COMMIT_UNKNOWN", errText)
    Err.Raise errNo, IIf(committing, "Commit", "ReplaceTable"), errText
End Function

Private Sub InsertRows(ByVal cn As Object, ByVal temp As String, ByVal names As String, ByVal nCols As Long, _
                       values() As String, ByVal nRows As Long)
    Dim first As Long, last As Long, r As Long, k As Long, lines() As String, items() As String
    ReDim items(1 To nCols)
    For first = 1 To nRows Step CHUNK_ROWS
        last = first + CHUNK_ROWS - 1
        If last > nRows Then last = nRows
        ReDim lines(first To last)
        For r = first To last
            For k = 1 To nCols
                items(k) = SqlText(values(r, k))
            Next k
            lines(r) = "(" & Join(items, ", ") & ")"
        Next r
        Exec cn, "INSERT INTO " & temp & " (" & names & ") VALUES" & vbLf & Join(lines, "," & vbLf)
    Next first
End Sub

' 操作者の USERID は USERS.COMMENT、氏名と部門は社員表から取得する
Private Function LogInsertSql(ByVal target As String, ByVal fileName As String, ByVal nRows As Long, _
                              ByVal loginUser As String, ByVal sqlUsed As String, ByVal comment As String) As String
    LogInsertSql = "INSERT INTO " & RequiredSetting("LOG_TABLE") & _
        " (TARGET_TABLE, FILE_NAME, ROW_COUNT, SF_LOGIN_USER," & _
        " EMP_USER_ID, EMP_NAME, EMP_DEPARTMENT, SQL_STATEMENT, REGISTERED_AT, USER_COMMENT)" & vbLf & _
        "SELECT " & SqlText(target) & ", " & SqlText(fileName) & ", " & nRows & ", " & SqlText(loginUser) & "," & _
        " u.COMMENT, e.SEI_NAME_JP, e.BUTEN_MEI, " & SqlText(sqlUsed) & ", CURRENT_TIMESTAMP(), " & _
        SqlText(comment) & vbLf & _
        "FROM (SELECT " & SqlText(loginUser) & " AS LOGIN_USER) d" & vbLf & _
        "LEFT JOIN " & SF_USERS_VIEW & " u ON u.DELETED_ON IS NULL" & _
        " AND (UPPER(u.NAME) = UPPER(d.LOGIN_USER) OR UPPER(u.LOGIN_NAME) = UPPER(d.LOGIN_USER))" & vbLf & _
        "LEFT JOIN " & EMPLOYEE_TABLE & " e ON TO_VARCHAR(e.ACCOUNT_ID) = TRIM(u.COMMENT)" & vbLf & _
        "QUALIFY ROW_NUMBER() OVER (ORDER BY u.CREATED_ON DESC NULLS LAST) = 1"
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
