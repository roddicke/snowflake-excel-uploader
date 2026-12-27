Option Explicit

' マスタを切り替えたら、前のファイルとチェック結果を消す
Private Sub Worksheet_Change(ByVal Target As Range)
    If Target.Address <> Me.Range("C4").MergeArea.Address And Target.Address <> "$C$4" Then Exit Sub
    On Error GoTo Done
    Application.EnableEvents = False
    ResetMain
Done:
    Application.EnableEvents = True
End Sub
