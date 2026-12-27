Attribute VB_Name = "modConfig"
Option Explicit
' 設定・列定義・メッセージの読み込み。
' 画面の文言や列定義はシート側にあり、VBA を変更せずに修正できる。

Public Type ColumnDef
    Label As String         ' Excel の見出し (日本語)
    DbName As String        ' Snowflake の列名
    Kind As String          ' digits / text / code / free
    MaxLength As Long
    IsPk As Boolean
    IsRequired As Boolean
End Type

' 社員表は参照のみなので stg でも本番を参照する。
' 画面には表示しない (シートに書かず、エラーメッセージでも伏せ字にする)
Public Const EMPLOYEE_TABLE As String = "NSDWH.PUBLIC.OP1AT002"
Public Const HIDDEN_TABLE As String = "OP1AT002"

Public Const APP_ERROR As Long = -2147220504    ' vbObjectError + 1000

' 現在の環境 (設定シートの ENV: stg / prd)
Public Function EnvName() As String
    EnvName = LCase$(Trim$(CStr(shConfig.Range("B3").Value)))
    If EnvName <> "stg" And EnvName <> "prd" Then RaiseApp Msg("ENV_INVALID")
End Function

' 設定シートの値のセル。A 列のキーで探し、stg は B 列、prd は C 列を返す
Public Function SettingCell(ByVal key As String) As Range
    Dim r As Long, col As Long
    col = IIf(EnvName() = "prd", 3, 2)
    For r = 6 To 40
        If CStr(shConfig.Cells(r, 1).Value) = key Then
            Set SettingCell = shConfig.Cells(r, col)
            Exit Function
        End If
    Next r
    RaiseApp Msg("SETTING_MISSING", key)
End Function

Public Function Setting(ByVal key As String) As String
    Setting = Trim$(CStr(SettingCell(key).Value))
End Function

Public Function RequiredSetting(ByVal key As String) As String
    RequiredSetting = Setting(key)
    If RequiredSetting = "" Then RaiseApp Msg("SETTING_EMPTY", key, EnvName())
End Function

Public Function SchemaPath() As String
    SchemaPath = RequiredSetting("DATABASE") & "." & RequiredSetting("SCHEMA")
End Function

Public Function MasterTable(ByVal code As String) As String
    MasterTable = SchemaPath() & "." & code
End Function

' ドロップダウンの表示名 (例: 【OP2ON125】システム利用可能ユーザマスタ) からコードを取得
Public Function MasterCodeOf(ByVal displayName As String) As String
    Dim r As Long
    r = 2
    Do While CStr(shColumns.Cells(r, 10).Value) <> ""
        If CStr(shColumns.Cells(r, 11).Value) = displayName Then
            MasterCodeOf = CStr(shColumns.Cells(r, 10).Value)
            Exit Function
        End If
        r = r + 1
    Loop
End Function

' 列定義シートから 1 マスタ分の列を読み込み、列数を返す
Public Function LoadColumns(ByVal code As String, cols() As ColumnDef) As Long
    Dim r As Long, n As Long
    r = 2
    Do While CStr(shColumns.Cells(r, 1).Value) <> ""
        If CStr(shColumns.Cells(r, 1).Value) = code Then
            n = n + 1
            ReDim Preserve cols(1 To n)
            cols(n).Label = CStr(shColumns.Cells(r, 2).Value)
            cols(n).DbName = CStr(shColumns.Cells(r, 3).Value)
            cols(n).Kind = CStr(shColumns.Cells(r, 4).Value)
            cols(n).MaxLength = CLng(shColumns.Cells(r, 5).Value)
            cols(n).IsPk = (CStr(shColumns.Cells(r, 6).Value) <> "")
            cols(n).IsRequired = (CStr(shColumns.Cells(r, 7).Value) <> "")
        End If
        r = r + 1
    Loop
    If n = 0 Then RaiseApp Msg("MASTER_UNKNOWN", code)
    LoadColumns = n
End Function

' メッセージシートの文言。{1} {2} … を引数で置き換える
Public Function Msg(ByVal key As String, ParamArray args() As Variant) As String
    Dim r As Long, i As Long, s As String
    r = 2
    Do While CStr(shMessages.Cells(r, 1).Value) <> ""
        If CStr(shMessages.Cells(r, 1).Value) = key Then
            s = Replace(CStr(shMessages.Cells(r, 2).Value), "\n", vbLf)
            For i = 0 To UBound(args)
                s = Replace(s, "{" & (i + 1) & "}", CStr(args(i)))
            Next i
            Msg = s
            Exit Function
        End If
        r = r + 1
    Loop
    Msg = key
End Function

Public Sub RaiseApp(ByVal text As String)
    Err.Raise APP_ERROR, "MasterTool", text
End Sub
