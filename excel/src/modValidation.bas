Attribute VB_Name = "modValidation"
Option Explicit
' Excel の読み込みとデータチェック (validation.py と同じルール)

' 先頭シートを読み込む (1 行目が見出し)。
' values(行, 列) は列定義の順、rowNos(行) は Excel 上の行番号
Public Sub ReadExcel(ByVal path As String, cols() As ColumnDef, ByVal nCols As Long, _
                     ByVal up As UploadData, values() As String, rowNos() As Long)
    Dim wb As Workbook, ws As Worksheet, raw As Variant
    Dim lastRow As Long, lastCol As Long, errNo As Long, errText As String

    up.FileName = Mid$(path, LastSeparator(path) + 1)
    CheckNotOpen up.FileName

    Set wb = OpenSource(path)
    On Error GoTo Failed
    Set ws = wb.Worksheets(1)
    lastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    lastCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If lastRow < 2 Then lastRow = 2          ' 必ず 2 次元配列で受け取るため
    If lastCol < 2 Then lastCol = 2
    raw = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).Value
    wb.Close False
    On Error GoTo 0

    ParseSheet raw, lastRow, lastCol, cols, nCols, up, values, rowNos
    Exit Sub
Failed:
    errNo = Err.Number
    errText = Err.Description
    CloseQuietly wb
    Err.Raise errNo, "ReadExcel", errText
End Sub

Private Function LastSeparator(ByVal path As String) As Long
    Dim i As Long
    For i = Len(path) To 1 Step -1
        If Mid$(path, i, 1) = "\" Or Mid$(path, i, 1) = "/" Then
            LastSeparator = i
            Exit Function
        End If
    Next i
End Function

' 同名のブックが開いていると、保存前の内容を読む恐れがあるため中止する
Private Sub CheckNotOpen(ByVal fileName As String)
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If LCase$(wb.Name) = LCase$(fileName) Then RaiseApp Msg("FILE_OPEN", fileName)
    Next wb
End Sub

' 読み取り専用・マクロ無効・リンク更新なしで開く
Private Function OpenSource(ByVal path As String) As Workbook
    Dim oldSecurity As Long, oldEvents As Boolean, errNo As Long, errText As String
    oldSecurity = Application.AutomationSecurity
    oldEvents = Application.EnableEvents
    On Error GoTo Failed
    Application.AutomationSecurity = 3       ' msoAutomationSecurityForceDisable
    Application.EnableEvents = False
    Set OpenSource = Workbooks.Open(path, 0, True)
    Application.AutomationSecurity = oldSecurity
    Application.EnableEvents = oldEvents
    Exit Function
Failed:
    errNo = Err.Number
    errText = Err.Description
    Application.AutomationSecurity = oldSecurity
    Application.EnableEvents = oldEvents
    Err.Raise errNo, "OpenSource", errText
End Function

Private Sub CloseQuietly(ByVal wb As Workbook)
    On Error Resume Next
    wb.Close False
End Sub

Private Sub ParseSheet(raw As Variant, ByVal lastRow As Long, ByVal lastCol As Long, _
                       cols() As ColumnDef, ByVal nCols As Long, ByVal up As UploadData, _
                       values() As String, rowNos() As Long)
    Dim srcCol() As Long, used() As Boolean, r As Long, c As Long, k As Long, n As Long
    Dim head As String, hit As Long, hasValue As Boolean

    ReDim srcCol(1 To nCols)
    ReDim used(1 To lastCol)
    up.Missing = ""
    up.Extra = ""

    ' 見出しは日本語名・DB 列名のどちらでも可。空白・改行・半角カナの違いは無視する
    For c = 1 To lastCol
        head = CellToText(raw(1, c))
        If head <> "" Then                   ' 見出しが空白の列は対象外
            used(c) = True
            hit = 0
            For k = 1 To nCols
                If NormalizeHeader(head) = NormalizeHeader(cols(k).Label) Or _
                   NormalizeHeader(head) = NormalizeHeader(cols(k).DbName) Then hit = k
            Next k
            If hit > 0 Then
                If srcCol(hit) <> 0 Then hit = 0   ' 同じ見出しが 2 つある場合は不要な列とする
            End If
            If hit > 0 Then
                srcCol(hit) = c
            Else
                up.Extra = up.Extra & IIf(up.Extra = "", "", ", ") & DisplayHeader(head)
            End If
        End If
    Next c
    For k = 1 To nCols
        If srcCol(k) = 0 Then up.Missing = up.Missing & IIf(up.Missing = "", "", ", ") & cols(k).Label
    Next k

    ReDim values(1 To lastRow, 1 To nCols)
    ReDim rowNos(1 To lastRow)
    For r = 2 To lastRow
        hasValue = False
        For c = 1 To lastCol
            If used(c) Then
                If CellToText(raw(r, c)) <> "" Then hasValue = True
            End If
        Next c
        If hasValue Then                     ' 完全に空白の行は除外
            n = n + 1
            rowNos(n) = r
            For k = 1 To nCols
                If srcCol(k) > 0 Then values(n, k) = CellToText(raw(r, srcCol(k)))
            Next k
        End If
    Next r
    up.RowCount = n
End Sub

' チェック結果。各要素は Array(行, 項目, 内容)
Public Function Validate(ByVal up As UploadData, cols() As ColumnDef, ByVal nCols As Long, _
                         values() As String, rowNos() As Long) As Collection
    Dim issues As New Collection, r As Long, k As Long, v As String
    Set Validate = issues

    If up.Missing <> "" Then issues.Add Array("-", "-", Msg("COL_MISSING", up.Missing))
    If up.Extra <> "" Then issues.Add Array("-", "-", Msg("COL_EXTRA", up.Extra))
    If issues.Count > 0 Then Exit Function
    If up.RowCount = 0 Then
        issues.Add Array("-", "-", Msg("NO_ROWS"))
        Exit Function
    End If

    For k = 1 To nCols
        For r = 1 To up.RowCount
            v = values(r, k)
            If v = "" Then
                If cols(k).IsRequired Then AddIssue issues, rowNos(r), cols(k).Label, Msg("REQUIRED")
            ElseIf v = ErrCell() Then
                AddIssue issues, rowNos(r), cols(k).Label, Msg("CELL_ERROR")
            Else
                Select Case cols(k).Kind
                    Case "digits"
                        If Not IsDigits(v) Then AddIssue issues, rowNos(r), cols(k).Label, Msg("DIGITS_ONLY", v)
                    Case "text"
                        If IsNumberText(v) Then AddIssue issues, rowNos(r), cols(k).Label, Msg("TEXT_NUMERIC", v)
                    Case "code"
                        If Not IsCodeText(v) Then AddIssue issues, rowNos(r), cols(k).Label, Msg("CODE_ONLY", v)
                End Select
                If cols(k).MaxLength > 0 And CharCount(v) > cols(k).MaxLength Then
                    AddIssue issues, rowNos(r), cols(k).Label, Msg("TOO_LONG", CStr(cols(k).MaxLength), v)
                End If
            End If
        Next r
    Next k
    CheckDuplicates issues, up.RowCount, cols, nCols, values, rowNos
End Function

Private Sub AddIssue(issues As Collection, ByVal rowNo As Long, ByVal col As String, ByVal text As String)
    issues.Add Array(CStr(rowNo), col, text)
End Sub

' 主キーの重複チェック。空白は '' として登録されるため、重複判定も '' として扱う
Private Sub CheckDuplicates(issues As Collection, ByVal n As Long, cols() As ColumnDef, ByVal nCols As Long, _
                            values() As String, rowNos() As Long)
    Dim keys() As String, idx() As Long, pkNames As String, shown As String
    Dim i As Long, j As Long, k As Long, rowsText As String

    ReDim keys(1 To n)
    ReDim idx(1 To n)
    For k = 1 To nCols
        If cols(k).IsPk Then
            pkNames = pkNames & IIf(pkNames = "", "", "/") & cols(k).Label
            For i = 1 To n
                keys(i) = keys(i) & values(i, k) & Chr$(2)
            Next i
        End If
    Next k
    If pkNames = "" Then Exit Sub
    For i = 1 To n
        idx(i) = i
    Next i
    SortIndex keys, idx, n

    i = 1
    Do While i <= n
        j = i
        Do While j < n
            If StrComp(keys(idx(j + 1)), keys(idx(i)), vbBinaryCompare) <> 0 Then Exit Do
            j = j + 1
        Loop
        If j > i Then
            shown = ""
            For k = 1 To nCols
                If cols(k).IsPk Then
                    shown = shown & IIf(shown = "", "", "/") & _
                            IIf(values(idx(i), k) = "", Msg("BLANK"), values(idx(i), k))
                End If
            Next k
            rowsText = ""
            For k = i To j
                rowsText = rowsText & IIf(rowsText = "", "", ", ") & rowNos(idx(k))
            Next k
            issues.Add Array("-", pkNames, Msg("PK_DUPLICATE", shown, rowsText))
        End If
        i = j + 1
    Loop
End Sub

' キーの昇順 (同じキーは元の行順) に並べ替える (シェルソート)
Private Sub SortIndex(keys() As String, idx() As Long, ByVal n As Long)
    Dim gap As Long, i As Long, j As Long, t As Long
    gap = n \ 2
    Do While gap > 0
        For i = gap + 1 To n
            t = idx(i)
            j = i
            Do While j > gap
                If Not KeyLess(keys, t, idx(j - gap)) Then Exit Do
                idx(j) = idx(j - gap)
                j = j - gap
            Loop
            idx(j) = t
        Next i
        gap = gap \ 2
    Loop
End Sub

Private Function KeyLess(keys() As String, ByVal a As Long, ByVal b As Long) As Boolean
    Dim c As Long
    c = StrComp(keys(a), keys(b), vbBinaryCompare)
    KeyLess = (c < 0) Or (c = 0 And a < b)
End Function
