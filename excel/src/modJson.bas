Attribute VB_Name = "modJson"
Option Explicit
' 最小限の JSON 読み書き。
' オブジェクト = キー付き Collection、配列 = Collection、null = Null、その他 = 文字列

Private mText As String
Private mPos As Long

Public Function ParseJson(ByVal text As String) As Collection
    Dim v As Variant
    mText = text
    mPos = 1
    ReadValue v
    If Not IsObject(v) Then RaiseApp Msg("BAD_RESPONSE")
    Set ParseJson = v
End Function

Private Sub ReadValue(ByRef result As Variant)
    Dim ch As String, first As Long, word As String
    SkipSpace
    ch = Mid$(mText, mPos, 1)
    Select Case ch
        Case "{", "["
            Set result = ReadItems(ch = "{")
        Case """"
            result = ReadString()
        Case Else
            first = mPos
            Do While mPos <= Len(mText)
                If InStr(1, ",]} " & vbCr & vbLf & vbTab, Mid$(mText, mPos, 1)) > 0 Then Exit Do
                mPos = mPos + 1
            Loop
            word = Mid$(mText, first, mPos - first)
            If word = "" Then RaiseApp Msg("BAD_RESPONSE")
            If word = "null" Then result = Null Else result = word
    End Select
End Sub

Private Function ReadItems(ByVal isObj As Boolean) As Collection
    Dim items As New Collection, v As Variant, key As String, closing As String
    closing = IIf(isObj, "}", "]")
    mPos = mPos + 1
    SkipSpace
    If Mid$(mText, mPos, 1) = closing Then
        mPos = mPos + 1
        Set ReadItems = items
        Exit Function
    End If
    Do
        If isObj Then
            SkipSpace
            key = ReadString()
            SkipSpace
            Expect ":"
        End If
        ReadValue v
        If isObj Then
            items.Add v, key
        Else
            items.Add v
        End If
        SkipSpace
        If Mid$(mText, mPos, 1) <> "," Then Exit Do
        mPos = mPos + 1
    Loop
    Expect closing
    Set ReadItems = items
End Function

Private Function ReadString() As String
    Dim s As String, q As Long, b As Long, ch As String
    Expect """"
    Do
        q = InStr(mPos, mText, """")
        If q = 0 Then RaiseApp Msg("BAD_RESPONSE")
        b = InStr(1, Mid$(mText, mPos, q - mPos), "\")
        If b = 0 Then
            ReadString = s & Mid$(mText, mPos, q - mPos)
            mPos = q + 1
            Exit Function
        End If
        b = mPos + b - 1
        s = s & Mid$(mText, mPos, b - mPos)
        ch = Mid$(mText, b + 1, 1)
        mPos = b + 2
        Select Case ch
            Case "n": s = s & vbLf
            Case "r": s = s & vbCr
            Case "t": s = s & vbTab
            Case "b": s = s & Chr$(8)
            Case "f": s = s & Chr$(12)
            Case "u"
                s = s & ChrW$(CLng("&H" & Mid$(mText, mPos, 4) & "&"))
                mPos = mPos + 4
            Case Else: s = s & ch
        End Select
    Loop
End Function

Private Sub Expect(ByVal ch As String)
    If Mid$(mText, mPos, 1) <> ch Then RaiseApp Msg("BAD_RESPONSE")
    mPos = mPos + 1
End Sub

Private Sub SkipSpace()
    Do While mPos <= Len(mText)
        If InStr(1, " " & vbCr & vbLf & vbTab, Mid$(mText, mPos, 1)) = 0 Then Exit Do
        mPos = mPos + 1
    Loop
End Sub

' オブジェクトの文字列項目。無い場合と null は ""
Public Function JsonText(ByVal obj As Collection, ByVal key As String) As String
    On Error Resume Next
    JsonText = CStr(obj.Item(key))
End Function

' オブジェクトの配列・オブジェクト項目。無い場合は Nothing
Public Function JsonChild(ByVal obj As Collection, ByVal key As String) As Collection
    On Error GoTo Missing
    Set JsonChild = obj.Item(key)
    Exit Function
Missing:
    Set JsonChild = Nothing
End Function

' JSON の文字列リテラル。ASCII 以外は \uXXXX にするため、文字コードの影響を受けない
Public Function JsonString(ByVal s As String) As String
    Dim i As Long, c As Long, p() As String
    If Len(s) = 0 Then
        JsonString = """"""
        Exit Function
    End If
    ReDim p(1 To Len(s))
    For i = 1 To Len(s)
        c = CodeOf(Mid$(s, i, 1))
        Select Case c
            Case 34, 92
                p(i) = "\" & Mid$(s, i, 1)
            Case 32 To 126
                p(i) = Mid$(s, i, 1)
            Case Else
                p(i) = "\u" & LCase$(Right$("0000" & Hex$(c), 4))
        End Select
    Next i
    JsonString = """" & Join(p, "") & """"
End Function
