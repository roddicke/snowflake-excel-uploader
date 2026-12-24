Attribute VB_Name = "modText"
Option Explicit
' 文字列処理 (validation.py の _cell_to_str / normalize_header に相当)

' 半角カナ U+FF61～U+FF9F に対応する全角文字のコード (16 進 4 桁ずつ)
Private Const KANA_MAP As String = _
    "3002300C300D300130FB30F230A130A330A530A730A930E330E530E730C330FC" & _
    "30A230A430A630A830AA30AB30AD30AF30B130B330B530B730B930BB30BD30BF" & _
    "30C130C430C630C830CA30CB30CC30CD30CE30CF30D230D530D830DB30DE30DF" & _
    "30E030E130E230E430E630E830E930EA30EB30EC30ED30EF30F33099309A"

' エラー値 (#N/A など) のセルを表す内部の目印
Public Function ErrCell() As String
    ErrCell = Chr$(1) & "ERR"
End Function

' 文字コード (0～65535)
Public Function CodeOf(ByVal ch As String) As Long
    CodeOf = AscW(ch) And &HFFFF&
End Function

Public Function IsSpaceCode(ByVal c As Long) As Boolean
    Select Case c
        Case 9 To 13, 28 To 32, &H85&, &HA0&, &H1680&, &H2000& To &H200A&, _
             &H2028&, &H2029&, &H202F&, &H205F&, &H3000&
            IsSpaceCode = True
    End Select
End Function

' 見えない文字 (ゼロ幅スペース、BOM など)
Private Function IsInvisibleCode(ByVal c As Long) As Boolean
    Select Case c
        Case &H200B& To &H200D&, &H2060&, &HFEFF&
            IsInvisibleCode = True
    End Select
End Function

' 見えない文字を除去し、前後の空白 (全角・改行・NBSP を含む) を取り除く
Public Function CleanText(ByVal s As String) As String
    Dim i As Long, first As Long, last As Long, t As String
    For i = 1 To Len(s)
        If Not IsInvisibleCode(CodeOf(Mid$(s, i, 1))) Then t = t & Mid$(s, i, 1)
    Next i
    first = 1
    last = Len(t)
    Do While first <= last
        If Not IsSpaceCode(CodeOf(Mid$(t, first, 1))) Then Exit Do
        first = first + 1
    Loop
    Do While last >= first
        If Not IsSpaceCode(CodeOf(Mid$(t, last, 1))) Then Exit Do
        last = last - 1
    Loop
    If last >= first Then CleanText = Mid$(t, first, last - first + 1)
End Function

' セルの値を文字列に統一する。空白は "" を返す
Public Function CellToText(ByVal v As Variant) As String
    Dim d As Double
    If IsError(v) Then
        CellToText = ErrCell()
        Exit Function
    End If
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    Select Case VarType(v)
        Case vbDate
            d = CDbl(v)
            If d >= 0 And d < 1 Then
                CellToText = TimeText(v)
            ElseIf d = Int(d) Then
                CellToText = DateText(v)
            Else
                CellToText = DateText(v) & " " & TimeText(v)
            End If
        Case vbBoolean
            If v Then CellToText = "True" Else CellToText = "False"
        Case vbString
            CellToText = CleanText(CStr(v))
        Case Else
            CellToText = NumberText(CDbl(v))
    End Select
End Function

' 地域設定の日付区切りに影響されない yyyy/mm/dd
Private Function DateText(ByVal v As Variant) As String
    DateText = Format$(Year(v), "0000") & "/" & Format$(Month(v), "00") & "/" & Format$(Day(v), "00")
End Function

Private Function TimeText(ByVal v As Variant) As String
    TimeText = Format$(Hour(v), "00") & ":" & Format$(Minute(v), "00") & ":" & Format$(Second(v), "00")
End Function

Private Function NumberText(ByVal d As Double) As String
    Dim s As String
    If d = Int(d) And Abs(d) < 1E+15 Then
        NumberText = Format$(d, "0")
        Exit Function
    End If
    s = Trim$(Str$(d))                       ' Str$ は常に "." を小数点に使う
    If Left$(s, 1) = "." Then s = "0" & s
    If Left$(s, 2) = "-." Then s = "-0" & Mid$(s, 2)
    NumberText = s
End Function

' 見出し比較用の正規化: 全角英数・半角カナを統一、空白と改行をすべて除去、大文字化
Public Function NormalizeHeader(ByVal s As String) As String
    Dim i As Long, c As Long, t As String, prev As Long
    For i = 1 To Len(s)
        c = CodeOf(Mid$(s, i, 1))
        If c >= &HFF01& And c <= &HFF5E& Then
            c = c - &HFEE0&
        ElseIf c >= &HFF61& And c <= &HFF9F& Then
            c = CLng("&H" & Mid$(KANA_MAP, (c - &HFF61&) * 4 + 1, 4) & "&")
        End If
        If c = &H3099& Or c = &H309A& Then
            ' 濁点・半濁点は直前のカナと合成する
            If Len(t) > 0 Then
                prev = CodeOf(Right$(t, 1))
                c = ComposeKana(prev, c)
                If c <> 0 Then t = Left$(t, Len(t) - 1) & ChrW$(c)
            End If
        ElseIf Not IsSpaceCode(c) Then
            t = t & ChrW$(c)
        End If
    Next i
    NormalizeHeader = UCase$(t)
End Function

Private Function ComposeKana(ByVal kana As Long, ByVal mark As Long) As Long
    If kana >= &H30CF& And kana <= &H30DB& And (kana - &H30CF&) Mod 3 = 0 Then
        ComposeKana = kana + IIf(mark = &H3099&, 1, 2)      ' ハ行
    ElseIf mark = &H3099& Then
        Select Case kana
            Case &H30AB& To &H30C1&
                If (kana - &H30AB&) Mod 2 = 0 Then ComposeKana = kana + 1   ' カ～チ
            Case &H30C4&, &H30C6&, &H30C8&
                ComposeKana = kana + 1                      ' ツ・テ・ト
            Case &H30A6&
                ComposeKana = &H30F4&                       ' ヴ
        End Select
    End If
End Function

' エラー表示用: 連続する空白・改行を半角スペース 1 つにする
Public Function DisplayHeader(ByVal s As String) As String
    Dim i As Long, t As String, inSpace As Boolean
    For i = 1 To Len(s)
        If IsSpaceCode(CodeOf(Mid$(s, i, 1))) Then
            If Not inSpace Then t = t & " "
            inSpace = True
        Else
            t = t & Mid$(s, i, 1)
            inSpace = False
        End If
    Next i
    DisplayHeader = Trim$(t)
End Function

' 文字数 (サロゲートペアは 1 文字と数える。Snowflake の VARCHAR(n) と同じ)
Public Function CharCount(ByVal s As String) As Long
    Dim i As Long, c As Long, n As Long
    For i = 1 To Len(s)
        c = CodeOf(Mid$(s, i, 1))
        If c < &HDC00& Or c > &HDFFF& Then n = n + 1
    Next i
    CharCount = n
End Function

Public Function IsDigits(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        If Not IsDigitCode(CodeOf(Mid$(s, i, 1))) Then Exit Function
    Next i
    IsDigits = True
End Function

Private Function IsDigitCode(ByVal c As Long) As Boolean
    IsDigitCode = (c >= 48 And c <= 57)
End Function

' 英数字・アンダースコア・ハイフンのみか
Public Function IsCodeText(ByVal s As String) As Boolean
    Dim i As Long, c As Long
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        c = CodeOf(Mid$(s, i, 1))
        If Not (IsDigitCode(c) Or (c >= 65 And c <= 90) Or (c >= 97 And c <= 122) _
                Or c = 95 Or c = 45) Then Exit Function
    Next i
    IsCodeText = True
End Function

' 数値だけの文字列か (符号・小数点・全角数字も数値とみなす)
Public Function IsNumberText(ByVal s As String) As Boolean
    Dim i As Long, c As Long, digits As Long, dots As Long
    For i = 1 To Len(s)
        c = CodeOf(Mid$(s, i, 1))
        If IsDigitCode(c) Or (c >= &HFF10& And c <= &HFF19&) Then
            digits = digits + 1
        ElseIf c = 46 Then
            dots = dots + 1
        ElseIf Not (i = 1 And (c = 43 Or c = 45)) Then
            Exit Function
        End If
    Next i
    IsNumberText = (digits > 0 And dots <= 1)
End Function

' Snowflake の文字列リテラル。空白は NULL。
' ASCII 以外は \uXXXX で書くため、ODBC や PC の文字コード設定で文字化けしない。
' ? と { は ODBC がパラメータ等と誤解しないように同じくエスケープする。
Public Function SqlText(ByVal s As String) As String
    Dim i As Long, c As Long, p() As String
    If Len(s) = 0 Then
        SqlText = "NULL"
        Exit Function
    End If
    ReDim p(1 To Len(s))
    For i = 1 To Len(s)
        c = CodeOf(Mid$(s, i, 1))
        Select Case c
            Case 39
                p(i) = "''"
            Case 92
                p(i) = "\\"
            Case &HD800& To &HDFFF&
                p(i) = Mid$(s, i, 1)         ' サロゲートペアはそのまま渡す
            Case 63, 123, 125
                p(i) = "\u" & Hex4(c)
            Case 32 To 126
                p(i) = Mid$(s, i, 1)
            Case Else
                p(i) = "\u" & Hex4(c)
        End Select
    Next i
    SqlText = "'" & Join(p, "") & "'"
End Function

Private Function Hex4(ByVal c As Long) As String
    Hex4 = LCase$(Right$("0000" & Hex$(c), 4))
End Function
