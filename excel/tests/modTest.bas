Attribute VB_Name = "modTest"
Option Explicit
' テスト用: LibreOffice から呼び出す入口

' 1 ファイルをチェックし、件数・値・チェック結果を返す
' (区切り: 項目 = Chr(31)、行 = Chr(30)、ブロック = Chr(29))
Public Function CheckAsText(ByVal code As String, ByVal path As String) As String
    Dim cols() As ColumnDef, nCols As Long, up As New UploadData, values() As String, rowNos() As Long
    Dim issues As Collection, i As Long, k As Long, s As String
    On Error GoTo Failed
    nCols = LoadColumns(code, cols)
    ReadExcel path, cols, nCols, up, values, rowNos
    Set issues = Validate(up, cols, nCols, values, rowNos)
    For i = 1 To up.RowCount
        s = s & rowNos(i)
        For k = 1 To nCols
            s = s & Chr$(31) & values(i, k)
        Next k
        s = s & Chr$(30)
    Next i
    s = s & Chr$(29)
    For i = 1 To issues.Count
        s = s & issues(i)(0) & Chr$(31) & issues(i)(1) & Chr$(31) & issues(i)(2) & Chr$(30)
    Next i
    CheckAsText = s
    Exit Function
Failed:
    CheckAsText = "ERROR " & Err.Number & " " & Err.Description
End Function

Public Sub SetUp(ByVal answer As Boolean, ByVal failOn As String, ByVal failStatus As Long, ByVal failBody As String, _
                 ByVal logged As String, ByVal pending As Long, ByVal folder As String, ByVal keyFile As String)
    gConfirm = answer
    gFailOn = failOn
    gFailStatus = failStatus
    gFailBody = failBody
    gLogged = logged
    gPending = pending
    gFolder = folder
    gKeyFile = keyFile
    gHttp = ""
    gExpiry = ""
    gLast = ""
End Sub

' OP2ON122 に n 行を登録する
Public Sub InsertMany(ByVal n As Long)
    Dim cols() As ColumnDef, nCols As Long, values() As String, r As Long, k As Long
    nCols = LoadColumns("OP2ON122", cols)
    ReDim values(1 To n, 1 To nCols)
    For r = 1 To n
        For k = 1 To nCols
            values(r, k) = CStr(r)
        Next k
    Next r
    ReplaceTable "OP2ON122", cols, nCols, values, n, "x.xlsx", ""
End Sub

Public Sub SetExpiry(ByVal s As String)
    gExpiry = s
End Sub

Public Function HttpLog() As String
    HttpLog = gHttp
End Function

Public Function LastMessage() As String
    LastMessage = gLast
End Function

Public Function ErrorCellIsMarked() As Boolean
    ErrorCellIsMarked = (CellToText(CVErr(2042)) = ErrCell())
End Function
