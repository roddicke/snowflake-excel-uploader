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

Public Sub SetUp(ByVal answer As Boolean, ByVal failOn As String, ByVal rowsAfter As Long)
    gConfirm = answer
    gFailOn = failOn
    gRows = rowsAfter
    gSql = ""
    gConnString = ""
    gLast = ""
End Sub

Public Function SqlLog() As String
    SqlLog = gSql
End Function

Public Function ConnString() As String
    ConnString = gConnString
End Function

Public Function LastMessage() As String
    LastMessage = gLast
End Function

Public Function ErrorCellIsMarked() As Boolean
    ErrorCellIsMarked = (CellToText(CVErr(2042)) = ErrCell())
End Function
