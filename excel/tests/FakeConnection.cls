Option Explicit
' テスト用: ADODB.Connection の代わりに SQL を記録する

Public ConnectionTimeout As Long
Public CommandTimeout As Long

Public Sub OpenFake(ByVal s As String)
    gConnString = s
End Sub

Public Sub CloseFake()
    gSql = gSql & "<CLOSE>" & Chr$(30)
End Sub

Public Function Execute(ByVal sql As String, Optional affected As Variant, Optional options As Variant) As Object
    Dim rs As New FakeRecordset
    gSql = gSql & sql & Chr$(30)
    If gFailOn <> "" Then
        If Left$(sql, Len(gFailOn)) = gFailOn Then
            Err.Raise 1001, "odbc", "Object 'NSDWH.PUBLIC.OP1AT002' does not exist"
        End If
    End If
    If InStr(1, sql, "SELECT COUNT(*)") = 1 Then
        rs.SetScalar IIf(InStr(1, gSql, "DELETE FROM") > 0, gRows, 7)
    ElseIf InStr(1, sql, "SELECT LOG_ID") = 1 Then
        rs.SetLog
    Else
        rs.SetScalar "TARO"
    End If
    Set Execute = rs
End Function
