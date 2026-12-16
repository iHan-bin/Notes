#set text(font: "Source Code Pro", size: 10pt)

#set raw(syntaxes: "VBScript.sublime-syntax")
#show raw: set text(font: "Source Code Pro")

#let Important = [*Important:*]

= EXCEL VBA Strings

#Important VBA string funcs dont change the original str. They return a new str with changes applied by the func. Assign the result
to original str to modify the original `str`.

```vbscript

Option Explicit

' Reads an equation such as   ['Net income'] / ['Revenue'] * 100
' Allowed: ['KPI name'], numbers, "text", + - * / ^ & = <> < > <= >=, brackets,
' ['KPI']@-3 = three months earlier.  ['KPI']@-11:0 = the last 12 months (a range).
' ['KPI']@202601:202603 = exactly those months, the same in every column.
' Excel functions  NAME(a, b, ...)  and PREV( ... ) = the same thing one month earlier.
' It only checks the syntax; Excel does the arithmetic.
Private mKind() As String        ' K = KPI, N = value, O = operator, F = function, P = PREV, ( ) ,
Private mA() As Long, mB() As Long   ' @ suffix: oldest and newest months back
Private mFix() As Boolean           ' True: mA / mB are fixed months (yyyymm)
Private mShift() As Long         ' months back, for each KPI
Private mText() As String
Private mPos() As Long
Private mCount As Long

Public Property Get Count() As Long
    Count = mCount
End Property

Private Sub AddTok(ByVal kind As String, ByVal txt As String, ByVal pos As Long)
    If mCount > UBound(mKind) Then
        ReDim Preserve mKind(0 To mCount * 2)
        ReDim Preserve mText(0 To mCount * 2)
        ReDim Preserve mPos(0 To mCount * 2)
        ReDim Preserve mA(0 To mCount * 2)
        ReDim Preserve mB(0 To mCount * 2)
        ReDim Preserve mFix(0 To mCount * 2)
    End If
    mKind(mCount) = kind
    mText(mCount) = txt
    mPos(mCount) = pos
    mCount = mCount + 1
End Sub

' True when the equation is valid; otherwise errMsg says what is wrong
Public Function Parse(ByVal text As String, ByRef errMsg As String) As Boolean
    Dim s As String, i As Long, j As Long, p As Long, n As Long, dots As Long
    Dim ch As String, c2 As String, nm As String
    Dim t As Long, k As String, expectOperand As Boolean, depth As Long, hasKpi As Boolean

    mCount = 0
    ReDim mKind(0 To 31)
    ReDim mText(0 To 31)
    ReDim mPos(0 To 31)
    ReDim mA(0 To 31)
    ReDim mB(0 To 31)
    ReDim mFix(0 To 31)
    errMsg = ""

    s = Replace(text, Chr(160), " ")
    s = Replace(s, vbTab, " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Trim$(s)
    n = Len(s)
    If n = 0 Then
        errMsg = "The equation is empty."
        Exit Function
    End If

    ' ---- split into tokens ----
    i = 1
    Do While i <= n
        ch = Mid$(s, i, 1)
        If ch = " " Then
            i = i + 1
        ElseIf ch = "[" Then
            j = i + 1
            Do While Mid$(s, j, 1) = " "
                j = j + 1
            Loop
            If Mid$(s, j, 1) <> "'" Then
                errMsg = "Write a KPI as ['name'] (position " & i & ")."
                Exit Function
            End If
            p = InStr(j + 1, s, "']")
            If p = 0 Then
                errMsg = "The KPI that starts at position " & i & " is not closed with ']."
                Exit Function
            End If
            nm = CleanText(Mid$(s, j + 1, p - j - 1))
            If nm = "" Then
                errMsg = "There is an empty KPI name at position " & i & "."
                Exit Function
            End If
            AddTok "K", nm, i
            i = p + 2
            If Mid$(s, i, 1) = "@" And Mid$(s, i + 1, 6) Like "######" Then
                t = mCount - 1
                mFix(t) = True
                mA(t) = CLng(Mid$(s, i + 1, 6))
                mB(t) = mA(t)
                i = i + 7
                If Mid$(s, i, 1) = ":" And Mid$(s, i + 1, 6) Like "######" Then
                    mB(t) = CLng(Mid$(s, i + 1, 6))
                    i = i + 7
                End If
                If mB(t) < mA(t) Then p = mA(t): mA(t) = mB(t): mB(t) = p
            ElseIf Mid$(s, i, 1) = "@" Then
                i = i + 1
                If Not ReadBack(s, i, mA(mCount - 1)) Then errMsg = BadOffset(i): Exit Function
                mB(mCount - 1) = mA(mCount - 1)
                If Mid$(s, i, 1) = ":" Then
                    i = i + 1
                    If Not ReadBack(s, i, mB(mCount - 1)) Then errMsg = BadOffset(i): Exit Function
                End If
                If mB(mCount - 1) > mA(mCount - 1) Then
                    p = mA(mCount - 1): mA(mCount - 1) = mB(mCount - 1): mB(mCount - 1) = p
                End If
            End If
        ElseIf (ch >= "0" And ch <= "9") Or ch = "." Then
            j = i
            dots = 0
            Do While j <= n
                c2 = Mid$(s, j, 1)
                If c2 = "." Then
                    dots = dots + 1
                ElseIf c2 < "0" Or c2 > "9" Then
                    Exit Do
                End If
                j = j + 1
            Loop
            nm = Mid$(s, i, j - i)
            If dots > 1 Or nm = "." Then
                errMsg = "'" & nm & "' at position " & i & " is not a valid number."
                Exit Function
            End If
            AddTok "N", nm, i
            i = j
        ElseIf ch Like "[A-Za-z]" Then
            j = i
            Do While Mid$(s, j, 1) Like "[A-Za-z0-9._]"
                j = j + 1
            Loop
            nm = UCase$(Mid$(s, i, j - i))
            p = j
            Do While Mid$(s, p, 1) = " "
                p = p + 1
            Loop
            If Mid$(s, p, 1) = "(" Then
                If nm = "PREV" Then
                    AddTok "P", "(", i
                Else
                    AddTok "F", nm & "(", i
                End If
                i = p + 1
            ElseIf nm = "TRUE" Or nm = "FALSE" Then
                AddTok "N", nm, i
                i = j
            Else
                errMsg = "'" & nm & "' at position " & i & " needs ( after it. Write KPIs as ['name']."
                Exit Function
            End If
        ElseIf ch = Chr$(34) Then
            p = InStr(i + 1, s, Chr$(34))
            If p = 0 Then
                errMsg = "The text at position " & i & " is not closed with a quote."
                Exit Function
            End If
            AddTok "N", Mid$(s, i, p - i + 1), i
            i = p + 1
        ElseIf ch = "<" Or ch = ">" Then
            c2 = Mid$(s, i + 1, 1)
            If c2 = "=" Or (ch = "<" And c2 = ">") Then
                AddTok "O", ch & c2, i
                i = i + 2
            Else
                AddTok "O", ch, i
                i = i + 1
            End If
        ElseIf InStr("+-*/^&=", ch) > 0 Then
            AddTok "O", ch, i
            i = i + 1
        ElseIf ch = "," Then
            AddTok ",", ",", i
            i = i + 1
        ElseIf AscW(ch) = 215 Then                 ' multiplication sign
            AddTok "O", "*", i
            i = i + 1
        ElseIf AscW(ch) = 247 Then                 ' division sign
            AddTok "O", "/", i
            i = i + 1
        ElseIf AscW(ch) = 8722 Then                ' minus sign
            AddTok "O", "-", i
            i = i + 1
        ElseIf ch = "(" Or ch = ")" Then
            AddTok ch, ch, i
            i = i + 1
        Else
            errMsg = "Unexpected '" & ch & "' at position " & i & _
                     ". Use ['KPI'], numbers, operators, ( ) and functions; separate arguments with a comma."
            Exit Function
        End If
    Loop

    ' ---- check the order of the pieces ----
    Dim stk As String, shift As Long        ' one letter per open bracket: ( F P
    ReDim mShift(0 To mCount)
    expectOperand = True
    For t = 0 To mCount - 1
        k = mKind(t)
        mShift(t) = shift
        If expectOperand Then
            If k = "K" Then
                If mA(t) <> mB(t) Then              ' a range must be a whole function argument
                    Dim alone As Boolean
                    alone = False
                    If t > 0 And t < mCount - 1 Then
                        alone = (mKind(t - 1) = "F" Or (mKind(t - 1) = "," And Right$(stk, 1) = "F")) _
                                And (mKind(t + 1) = "," Or mKind(t + 1) = ")")
                    End If
                    If Not alone Then
                        errMsg = "A month range must be inside a function, for example AVERAGE(['KPI']@-2:0)."
                        Exit Function
                    End If
                End If
            End If
            If k = "K" Or k = "N" Then
                expectOperand = False
                If k = "K" Then hasKpi = True
            ElseIf k = "(" Or k = "F" Or k = "P" Then
                stk = stk & k
                If k = "P" Then shift = shift + 1
            ElseIf k = "O" And (mText(t) = "+" Or mText(t) = "-") Then
                ' a sign in front of a value: keep waiting for the value
            ElseIf k = ")" And t > 0 Then
                If mKind(t - 1) <> "F" Then
                    errMsg = "Something is missing before ) at position " & mPos(t) & "."
                    Exit Function
                End If
                stk = Left$(stk, Len(stk) - 1)      ' function without arguments
                expectOperand = False
            Else
                errMsg = "Expected a KPI, a value or a function at position " & mPos(t) & "."
                Exit Function
            End If
        Else
            If k = "O" Then
                expectOperand = True
            ElseIf k = "," And Right$(stk, 1) = "F" Then
                expectOperand = True
            ElseIf k = ")" Then
                If stk = "" Then
                    errMsg = "There is a ) without a matching ( at position " & mPos(t) & "."
                    Exit Function
                End If
                If Right$(stk, 1) = "P" Then shift = shift - 1
                stk = Left$(stk, Len(stk) - 1)
            Else
                errMsg = "Expected an operator or ) at position " & mPos(t) & "."
                Exit Function
            End If
        End If
    Next t

    If expectOperand Then
        errMsg = "The equation ends too early: add a KPI or number at the end."
        Exit Function
    End If
    If stk <> "" Then
        errMsg = "Missing ): " & Len(stk) & " bracket(s) are not closed."
        Exit Function
    End If
    If Not hasKpi Then
        errMsg = "The equation must use at least one KPI, written as ['name']."
        Exit Function
    End If
    Parse = True
End Function

' Reads 0 or -n at position i (up to 120 months back)
Private Function ReadBack(ByVal s As String, ByRef i As Long, ByRef back As Long) As Boolean
    Dim neg As Boolean, digits As String
    If Mid$(s, i, 1) = "-" Then neg = True: i = i + 1
    Do While Mid$(s, i, 1) Like "[0-9]"
        digits = digits & Mid$(s, i, 1)
        i = i + 1
    Loop
    If digits = "" Or Len(digits) > 3 Then Exit Function
    back = CLng(digits)
    If back > 120 Or (back > 0 And Not neg) Then Exit Function
    ReadBack = True
End Function

Private Function BadOffset(ByVal pos As Long) As String
    BadOffset = "Check the month after @ (position " & pos & "): use @0, @-3 or @-11:0."
End Function

' The months one KPI token needs, oldest first: "months back|name" or "Fyyyymm|name"
Private Function TokenKeys(ByVal t As Long) As Collection
    Dim res As Collection, b As Long
    Set res = New Collection
    If mFix(t) Then
        b = mA(t)
        Do While b <= mB(t)
            res.Add "F" & b & "|" & mText(t)
            If b Mod 100 >= 12 Then b = (b \ 100 + 1) * 100 + 1 Else b = b + 1
        Loop
    Else
        For b = mShift(t) + mA(t) To mShift(t) + mB(t) Step -1
            res.Add b & "|" & mText(t)
        Next b
    End If
    Set TokenKeys = res
End Function

' Each distinct KPI + month combination
Public Function RefKeys() As Collection
    Dim res As Collection, seen As Object, t As Long, key As Variant
    Set res = New Collection
    Set seen = NewDict()
    For t = 0 To mCount - 1
        If mKind(t) = "K" Then
            For Each key In TokenKeys(t)
                If Not seen.Exists(key) Then
                    seen(key) = 1
                    res.Add key
                End If
            Next key
        End If
    Next t
    Set RefKeys = res
End Function

' Column number of an address such as C6 or $C$6 (no dependence on the active sheet)
Private Function ColOf(ByVal a As String) As Long
    Dim i As Long, ch As String
    a = Replace(a, "$", "")
    For i = 1 To Len(a)
        ch = UCase$(Mid$(a, i, 1))
        If ch < "A" Or ch > "Z" Then Exit For
        ColOf = ColOf * 26 + (Asc(ch) - 64)
    Next i
End Function

' Excel formula text (without "="). refs: key -> cell address.
' A range becomes C6:E6 when the months sit side by side, otherwise a list C6,E6,G6.
Public Function ToExcel(ByVal refs As Object) As String
    Dim t As Long, s As String, key As Variant, a As String, first As String
    Dim lst As String, side As Boolean, col As Long, prevCol As Long
    For t = 0 To mCount - 1
        If mKind(t) <> "K" Then
            s = s & mText(t)
        Else
            lst = "": side = True: prevCol = 0
            For Each key In TokenKeys(t)
                a = refs(key)
                col = ColOf(a)
                If prevCol = 0 Then
                    first = a
                    lst = a
                Else
                    lst = lst & "," & a
                    If col <> prevCol + 1 Then side = False
                End If
                prevCol = col
            Next key
            If side And lst <> first Then lst = first & ":" & a
            s = s & lst
        End If
    Next t
    ToExcel = s
End Function


```

