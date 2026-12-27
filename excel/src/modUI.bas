Attribute VB_Name = "modUI"
Option Explicit
' ボタンから呼び出す処理

Private Const ISSUE_ROW As Long = 15      ' エラー一覧の先頭行 (見出しの次)
Private Const LOG_ROW As Long = 11        ' 更新履歴の先頭行 (見出しの次)
Private Const LOG_COLS As Long = 11

' [ファイル選択・チェック]
Public Sub SelectAndCheck()
    Dim path As Variant
    path = Application.GetOpenFilename("Excel (*.xlsx),*.xlsx", , Msg("PICK_FILE", CStr(shMain.Range("C4").Value)))
    If VarType(path) = vbBoolean Then Exit Sub
    CheckFile CStr(path)
End Sub

' ファイルを読み込んでチェックし、結果を画面に表示する。問題がなければ True
Public Function CheckFile(ByVal path As String) As Boolean
    Dim cols() As ColumnDef, nCols As Long, up As New UploadData, values() As String, rowNos() As Long
    On Error GoTo Failed
    CheckFile = LoadAndCheck(path, cols, nCols, up, values, rowNos)
    Exit Function
Failed:
    ShowStatus Msg("READ_FAILED", SafeError(Err.Description))
End Function

Private Function LoadAndCheck(ByVal path As String, cols() As ColumnDef, nCols As Long, ByVal up As UploadData, _
                              values() As String, rowNos() As Long) As Boolean
    Dim code As String, issues As Collection, status As String
    ClearResult
    shMain.Range("C6").Value = path
    code = SelectedMaster()
    nCols = LoadColumns(code, cols)
    ReadExcel path, cols, nCols, up, values, rowNos
    Set issues = Validate(up, cols, nCols, values, rowNos)
    WritePreview cols, nCols, up.RowCount, values, rowNos

    If issues.Count > 0 Then
        WriteIssues issues
        status = Msg("CHECK_NG", CStr(issues.Count))
    Else
        status = Msg("CHECK_OK", CStr(up.RowCount))
        LoadAndCheck = True
    End If
    ShowStatus status & FileNameWarning(up.FileName, code)
End Function

Private Function FileNameWarning(ByVal fileName As String, ByVal code As String) As String
    If InStr(1, fileName, Msg("FILE_PREFIX", code)) = 0 Then
        FileNameWarning = vbLf & Msg("FILE_NAME_WARN", Msg("FILE_PREFIX", code))
    End If
End Function

Private Function SelectedMaster() As String
    SelectedMaster = MasterCodeOf(CStr(shMain.Range("C4").Value))
    If SelectedMaster = "" Then RaiseApp Msg("MASTER_UNKNOWN", CStr(shMain.Range("C4").Value))
End Function

' [更新実行] チェック後にファイルが変更されている可能性があるため、必ず読み直してチェックする
Public Sub RunUpdate()
    Dim cols() As ColumnDef, nCols As Long, up As New UploadData, values() As String, rowNos() As Long
    Dim path As String, code As String, current As Long, n As Long, text As String
    Dim errSource As String

    On Error GoTo Failed
    path = CStr(shMain.Range("C6").Value)
    If path = "" Then RaiseApp Msg("NO_FILE")
    If Not LoadAndCheck(path, cols, nCols, up, values, rowNos) Then
        Notify CStr(shMain.Range("C7").Value), vbExclamation
        Exit Sub
    End If
    code = SelectedMaster()

    Application.StatusBar = Msg("CONNECTING")
    current = CountRows(MasterTable(code))
    CheckKeyExpiry
    text = Msg("CONFIRM", EnvName(), MasterTable(code), up.FileName, CStr(current), CStr(up.RowCount)) & _
           FileNameWarning(up.FileName, code)
    If Not Confirm(text) Then
        ShowStatus Msg("CANCELLED")
        GoTo Done
    End If

    Application.StatusBar = Msg("UPDATING")
    n = ReplaceTable(code, cols, nCols, values, up.RowCount, up.FileName, _
                     CleanText(CStr(shMain.Range("C8").Value)))
    text = Msg("UPDATED", CStr(shMain.Range("C4").Value), CStr(n))
    ShowStatus text
    shMain.Range("C8").Value = ""
    Notify text, vbInformation
Done:
    Application.StatusBar = False
    Exit Sub
Failed:
    errSource = Err.Source
    text = SafeError(Err.Description)
    SaveDetail
    If errSource <> "Commit" Then text = Msg("UPDATE_FAILED", text)
    Application.StatusBar = False
    ShowStatus text
    Notify text, vbCritical
End Sub

' [更新履歴を取得]
Public Sub FetchHistory()
    Dim result As Collection, row As Variant, code As String, r As Long, k As Long, n As Long, text As String
    Dim out() As Variant, dateFrom As Date, dateTo As Date
    On Error GoTo Failed
    code = MasterCodeOf(CStr(shLog.Range("C5").Value))     ' （すべて）の場合は ""
    dateFrom = DateCell("C3")
    dateTo = DateCell("C4")
    ClearBelow shLog, LOG_ROW, LOG_COLS + 1
    Application.StatusBar = Msg("CONNECTING")
    Set result = RunSql(LogSelectSql(dateFrom, dateTo, code))
    CheckKeyExpiry
    n = result.Count
    If n > 0 Then
        ReDim out(1 To n, 1 To LOG_COLS)
        For Each row In result
            r = r + 1
            For k = 1 To LOG_COLS
                If Not IsNull(row(k)) Then out(r, k) = CStr(row(k))
            Next k
        Next row
        PutText shLog, LOG_ROW, 2, out, n, LOG_COLS
    End If
    shLog.Range("C6").Value = Msg("LOG_COUNT", CStr(n))
    Application.StatusBar = False
    Exit Sub
Failed:
    text = Msg("LOG_FAILED", SafeError(Err.Description))
    SaveDetail
    Application.StatusBar = False
    shLog.Range("C6").Value = text
    Notify text, vbCritical
End Sub

Private Function DateCell(ByVal address As String) As Date
    Dim v As Variant
    v = shLog.Range(address).Value
    If IsEmpty(v) Or Not (IsDate(v) Or IsNumeric(v)) Then RaiseApp Msg("DATE_INVALID")
    DateCell = CDate(v)
End Function

' [Excelで保存] 表示中の更新履歴を新しいブックに保存する
Public Sub ExportHistory()
    Dim path As String, wb As Workbook, n As Long
    On Error GoTo Failed
    n = LastRowOf(shLog, 2) - LOG_ROW + 1
    If n < 1 Then RaiseApp Msg("LOG_EMPTY")
    path = PickSavePath(Msg("LOG_FILE", Format$(DateCell("C3"), "yyyymmdd"), Format$(DateCell("C4"), "yyyymmdd")))
    If path = "" Then Exit Sub
    Set wb = Workbooks.Add
    PutText wb.Worksheets(1), 1, 1, shLog.Range(shLog.Cells(LOG_ROW - 1, 2), _
            shLog.Cells(LOG_ROW + n - 1, LOG_COLS + 1)).Value, n + 1, LOG_COLS
    wb.Worksheets(1).Rows(1).Font.Bold = True
    wb.SaveAs path, 51                               ' xlOpenXMLWorkbook
    wb.Close False
    Notify Msg("LOG_SAVED", path), vbInformation
    Exit Sub
Failed:
    Notify SafeError(Err.Description), vbExclamation
End Sub

' [接続テスト] 参照だけを行い、データは変更しない
Public Sub TestConnection()
    Dim text As String, r As Long
    On Error GoTo Failed
    Application.StatusBar = Msg("CONNECTING")
    text = Msg("TEST_USER", EnvName(), Scalar("SELECT CURRENT_USER()"), _
               Scalar("SELECT CURRENT_ROLE()"), Scalar("SELECT CURRENT_WAREHOUSE()"))
    r = 2
    Do While CStr(shColumns.Cells(r, 10).Value) <> ""
        text = text & vbLf & TestTable(MasterTable(CStr(shColumns.Cells(r, 10).Value)), "")
        r = r + 1
    Loop
    text = text & vbLf & TestTable(RequiredSetting("LOG_TABLE"), "")
    text = text & vbLf & TestTable(EMPLOYEE_TABLE, Msg("EMPLOYEE_LABEL"))
    If RefreshKeyExpiry() Then
        text = text & vbLf & "OK  " & Msg("EXPIRY_LABEL")
    Else
        text = text & vbLf & "--  " & Msg("EXPIRY_LABEL") & ": " & Msg("EXPIRY_MANUAL") & " " & gApiDetail
    End If
    gApiDetail = ""
    Application.StatusBar = False
    Notify text, vbInformation
    Exit Sub
Failed:
    text = Msg("CONNECT_FAILED", SafeError(Err.Description)) & vbLf & gApiDetail
    Application.StatusBar = False
    Notify text, vbCritical
End Sub

Private Function TestTable(ByVal tableName As String, ByVal label As String) As String
    Dim dummy As String
    If label = "" Then label = tableName
    On Error GoTo Failed
    dummy = Scalar("SELECT 1 FROM " & tableName & " LIMIT 1")
    TestTable = "OK  " & label
    Exit Function
Failed:
    TestTable = "NG  " & label & ": " & gApiDetail
End Function

' 有効期限の警告を最新にする。取得に失敗しても利用者には知らせない
Private Sub CheckKeyExpiry()
    Dim dummy As Boolean
    dummy = RefreshKeyExpiry()
    gApiDetail = ""
End Sub

' エラーの詳細は利用者の画面には出さず、管理者用の「設定」シートに残す
Private Sub SaveDetail()
    If gApiDetail = "" Then Exit Sub
    shConfig.Range("B4").Value = Format$(Now, "yyyy/mm/dd hh:nn:ss") & "  " & gApiDetail
    gApiDetail = ""
End Sub

' 管理者用シートの表示を切り替える (Alt+F8 から実行する。ボタンは置かない)
Public Sub AdminSheets()
    Dim state As Long
    state = IIf(shConfig.Visible = xlSheetVisible, xlSheetVeryHidden, xlSheetVisible)
    shConfig.Visible = state
    shColumns.Visible = state
    shMessages.Visible = state
    If state = xlSheetVisible Then shConfig.Activate
End Sub

' ---- 画面表示 ----------------------------------------------------------------

' マスタを切り替えたとき、前のマスタの結果を消す
Public Sub ResetMain()
    ClearResult
    shMain.Range("C6").Value = ""
End Sub

Private Sub ClearResult()
    shMain.Range("C7").Value = ""
    ClearBelow shMain, ISSUE_ROW, 4
    shPreview.Cells.ClearContents
End Sub

Private Sub ShowStatus(ByVal text As String)
    shMain.Range("C7").Value = text
End Sub

Private Sub WriteIssues(issues As Collection)
    Dim out() As Variant, i As Long, k As Long
    ReDim out(1 To issues.Count, 1 To 3)
    For i = 1 To issues.Count
        For k = 1 To 3
            out(i, k) = issues(i)(k - 1)
        Next k
    Next i
    PutText shMain, ISSUE_ROW, 2, out, issues.Count, 3
End Sub

Private Sub WritePreview(cols() As ColumnDef, ByVal nCols As Long, ByVal nRows As Long, _
                         values() As String, rowNos() As Long)
    Dim out() As Variant, r As Long, k As Long
    ReDim out(0 To nRows, 0 To nCols)
    out(0, 0) = Msg("ROW_LABEL")
    For k = 1 To nCols
        out(0, k) = cols(k).Label
    Next k
    For r = 1 To nRows
        out(r, 0) = CStr(rowNos(r))
        For k = 1 To nCols
            out(r, k) = IIf(values(r, k) = ErrCell(), "#ERROR", values(r, k))
        Next k
    Next r
    PutText shPreview, 1, 1, out, nRows + 1, nCols + 1
End Sub

' 文字列書式で書き込む (先頭の 0 や = で始まる値もそのまま表示するため)
Private Sub PutText(ByVal ws As Worksheet, ByVal topRow As Long, ByVal leftCol As Long, out As Variant, _
                    ByVal nRows As Long, ByVal nCols As Long)
    With ws.Range(ws.Cells(topRow, leftCol), ws.Cells(topRow + nRows - 1, leftCol + nCols - 1))
        .NumberFormat = "@"
        .Value = out
    End With
End Sub

Private Function LastRowOf(ByVal ws As Worksheet, ByVal col As Long) As Long
    LastRowOf = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
End Function

Private Sub ClearBelow(ByVal ws As Worksheet, ByVal topRow As Long, ByVal lastCol As Long)
    Dim last As Long
    last = LastRowOf(ws, 2)
    If last >= topRow Then ws.Range(ws.Cells(topRow, 2), ws.Cells(last, lastCol)).ClearContents
End Sub
