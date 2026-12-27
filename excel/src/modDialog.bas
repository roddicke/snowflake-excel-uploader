Attribute VB_Name = "modDialog"
Option Explicit
' メッセージボックス (テスト時はこのモジュールを差し替える)

Public Function Confirm(ByVal text As String) As Boolean
    ' 誤操作を防ぐため、既定のボタンは「いいえ」
    Confirm = (MsgBox(text, vbYesNo + vbExclamation + vbDefaultButton2, Msg("APP_TITLE")) = vbYes)
End Function

Public Sub Notify(ByVal text As String, ByVal icon As Long)
    MsgBox text, icon, Msg("APP_TITLE")
End Sub
