Option Explicit
Private mValue As Variant
Private mRows As Variant
Public EOF As Boolean

Public Sub SetScalar(ByVal v As Variant)
    mValue = v
End Sub

Public Sub SetLog()
    Dim a(0 To 10, 0 To 1) As Variant, i As Long
    For i = 0 To 10
        a(i, 0) = "v" & i
        a(i, 1) = Null
    Next i
    a(3, 0) = 1468
    a(10, 0) = "=1+1"
    mRows = a
End Sub

Public Function Fields(ByVal i As Long) As Object
    Dim f As New FakeField
    f.Value = mValue
    Set Fields = f
End Function

Public Function GetRows() As Variant
    GetRows = mRows
End Function

Public Sub CloseFake()
End Sub
