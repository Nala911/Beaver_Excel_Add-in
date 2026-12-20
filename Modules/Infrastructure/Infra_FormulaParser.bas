Attribute VB_Name = "Infra_FormulaParser"
Option Explicit

' @Module: Infra_FormulaParser
' @Category: Infrastructure
' @Description: Pure formula tokenizer, A1 coordinate parser, Named Range / Table resolver, and range intersection utilities.
' @ManagedBy: BeaverAddin Agent
' @Dependencies: TraceReference, Infra_Error

Private Const MAX_EXCEL_ROW As Long = 1048576
Private Const MAX_EXCEL_COL As Long = 16384

Public Function ParseFormulaReferences(ByVal formulaText As String, ByVal defaultSheetName As String, Optional ByVal wb As Workbook = Nothing, Optional ByVal symbolMap As Object = Nothing) As Collection
    Dim tracker As Object: Set tracker = Infra_Error.Track("ParseFormulaReferences")
    On Error GoTo ErrHandler

    Dim refs As New Collection
    Set ParseFormulaReferences = refs

    Dim trimmed As String
    trimmed = Trim$(formulaText)
    If trimmed = vbNullString Then GoTo CleanExit
    If Left$(trimmed, 1) <> "=" Then GoTo CleanExit

    Dim symbols As Object
    If Not symbolMap Is Nothing Then
        Set symbols = symbolMap
    ElseIf Not wb Is Nothing Then
        Set symbols = BuildWorkbookSymbolMap(wb)
    End If

    Dim seen As Object
    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare

    Dim workText As String
    workText = MaskFormulaStringsAndErrors(Mid$(trimmed, 2))

    Dim textLen As Long
    textLen = Len(workText)
    Dim i As Long
    i = 1

    Do While i <= textLen
        Dim ch As String
        ch = Mid$(workText, i, 1)

        If ch = "'" Then
            Dim qNext As Long
            qNext = ParseQuotedReferenceToken(workText, i, defaultSheetName, symbols, refs, seen)
            i = qNext
        ElseIf ch = "[" Then
            Dim bNext As Long
            bNext = ParseExternalBracketToken(workText, i, defaultSheetName, refs, seen)
            i = bNext
        ElseIf IsIdentStartChar(ch) And IsTokenBoundaryBefore(workText, i) Then
            Dim uNext As Long
            uNext = ParseIdentifierOrA1Token(workText, i, defaultSheetName, symbols, refs, seen)
            i = uNext
        ElseIf (ch = "$" Or IsDigitChar(ch)) And IsTokenBoundaryBefore(workText, i) Then
            Dim rNext As Long
            rNext = ParseDollarOrRowToken(workText, i, defaultSheetName, refs, seen)
            i = rNext
        Else
            i = i + 1
        End If
    Loop

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "ParseFormulaReferences", Err
    Resume CleanExit
End Function

Public Function ContainsVolatileDynamicFunction(ByVal formulaText As String) As Boolean
    Dim tracker As Object: Set tracker = Infra_Error.Track("ContainsVolatileDynamicFunction")
    On Error GoTo ErrHandler

    Dim workText As String
    workText = UCase$(MaskFormulaStringsAndErrors(formulaText))
    ContainsVolatileDynamicFunction = (HasFunctionToken(workText, "INDIRECT") Or HasFunctionToken(workText, "OFFSET"))

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "ContainsVolatileDynamicFunction", Err
    Resume CleanExit
End Function

Public Function BuildWorkbookSymbolMap(ByVal wb As Workbook) As Object
    Dim tracker As Object: Set tracker = Infra_Error.Track("BuildWorkbookSymbolMap")
    On Error GoTo ErrHandler

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    If wb Is Nothing Then
        Set BuildWorkbookSymbolMap = dict
        GoTo CleanExit
    End If

    Dim namesDict As Object
    Set namesDict = CreateObject("Scripting.Dictionary")
    namesDict.CompareMode = vbTextCompare

    Dim nm As Name
    On Error Resume Next
    For Each nm In wb.Names
        Dim nmName As String
        Dim nmRefers As String
        nmName = nm.Name
        nmRefers = CStr(nm.RefersTo)
        If Err.Number = 0 And nmName <> vbNullString And nmRefers <> vbNullString Then
            Dim keyName As String
            keyName = UCase$(nmName)
            If Not namesDict.Exists(keyName) Then
                namesDict.Add keyName, nmRefers
            End If
        End If
        Err.Clear
    Next nm
    On Error GoTo ErrHandler

    Dim tablesDict As Object
    Set tablesDict = CreateObject("Scripting.Dictionary")
    tablesDict.CompareMode = vbTextCompare

    Dim ws As Worksheet
    Dim lo As ListObject
    On Error Resume Next
    For Each ws In wb.Worksheets
        For Each lo In ws.ListObjects
            If Err.Number = 0 Then
                Dim tblKey As String
                tblKey = UCase$(lo.Name)
                If Not tablesDict.Exists(tblKey) Then
                    Dim loAddr As String
                    loAddr = lo.Range.Address(False, False)
                    tablesDict.Add tblKey, "'" & Replace(ws.Name, "'", "''") & "'!" & loAddr
                End If
            End If
            Err.Clear
        Next lo
    Next ws
    On Error GoTo ErrHandler

    Set dict("Names") = namesDict
    Set dict("Tables") = tablesDict
    Set BuildWorkbookSymbolMap = dict

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "BuildWorkbookSymbolMap", Err
    Resume CleanExit
End Function

Public Function TryParseA1Bounds(ByVal addrText As String, ByRef r1 As Long, ByRef c1 As Long, ByRef r2 As Long, ByRef c2 As Long) As Boolean
    Dim tracker As Object: Set tracker = Infra_Error.Track("TryParseA1Bounds")
    On Error GoTo ErrHandler

    Dim clean As String
    clean = UCase$(Replace(Trim$(addrText), "$", vbNullString))
    If clean = vbNullString Then GoTo CleanExit

    Dim colonPos As Long
    colonPos = InStr(1, clean, ":", vbBinaryCompare)

    If colonPos = 0 Then
        If TryParseSingleCell(clean, r1, c1) Then
            r2 = r1
            c2 = c1
            TryParseA1Bounds = True
        End If
    Else
        Dim leftPart As String
        Dim rightPart As String
        leftPart = Left$(clean, colonPos - 1)
        rightPart = Mid$(clean, colonPos + 1)

        If TryParseSingleCell(leftPart, r1, c1) And TryParseSingleCell(rightPart, r2, c2) Then
            NormalizeBoundOrder r1, c1, r2, c2
            TryParseA1Bounds = True
        ElseIf IsPureLetters(leftPart) And IsPureLetters(rightPart) Then
            c1 = ColLettersToNumber(leftPart)
            c2 = ColLettersToNumber(rightPart)
            If c1 >= 1 And c1 <= MAX_EXCEL_COL And c2 >= 1 And c2 <= MAX_EXCEL_COL Then
                r1 = 1
                r2 = MAX_EXCEL_ROW
                NormalizeBoundOrder r1, c1, r2, c2
                TryParseA1Bounds = True
            End If
        ElseIf IsPureDigits(leftPart) And IsPureDigits(rightPart) Then
            r1 = CLng(Val(leftPart))
            r2 = CLng(Val(rightPart))
            If r1 >= 1 And r1 <= MAX_EXCEL_ROW And r2 >= 1 And r2 <= MAX_EXCEL_ROW Then
                c1 = 1
                c2 = MAX_EXCEL_COL
                NormalizeBoundOrder r1, c1, r2, c2
                TryParseA1Bounds = True
            End If
        End If
    End If

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "TryParseA1Bounds", Err
    Resume CleanExit
End Function

Public Function RangesIntersect(ByVal r1a As Long, ByVal c1a As Long, ByVal r2a As Long, ByVal c2a As Long, ByVal r1b As Long, ByVal c1b As Long, ByVal r2b As Long, ByVal c2b As Long) As Boolean
    Dim tracker As Object: Set tracker = Infra_Error.Track("RangesIntersect")
    On Error GoTo ErrHandler

    RangesIntersect = (r1a <= r2b And r2a >= r1b And c1a <= c2b And c2a >= c1b)

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "RangesIntersect", Err
    Resume CleanExit
End Function

Public Function NormalizeAddress(ByVal addrText As String) As String
    Dim tracker As Object: Set tracker = Infra_Error.Track("NormalizeAddress")
    On Error GoTo ErrHandler

    NormalizeAddress = UCase$(Replace(Trim$(addrText), "$", vbNullString))

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "NormalizeAddress", Err
    Resume CleanExit
End Function

Public Function Expand3DSheetNames(ByVal wb As Workbook, ByVal startSheet As String, ByVal endSheet As String) As Collection
    Dim tracker As Object: Set tracker = Infra_Error.Track("Expand3DSheetNames")
    On Error GoTo ErrHandler

    Dim result As New Collection
    Set Expand3DSheetNames = result

    If wb Is Nothing Then GoTo CleanExit
    If startSheet = vbNullString Then GoTo CleanExit

    If endSheet = vbNullString Or StrComp(startSheet, endSheet, vbTextCompare) = 0 Then
        result.Add startSheet
        GoTo CleanExit
    End If

    Dim idxStart As Long
    Dim idxEnd As Long
    Dim idx As Long
    idxStart = 0
    idxEnd = 0

    For idx = 1 To wb.Worksheets.Count
        Dim wsName As String
        wsName = wb.Worksheets(idx).Name
        If StrComp(wsName, startSheet, vbTextCompare) = 0 Then idxStart = idx
        If StrComp(wsName, endSheet, vbTextCompare) = 0 Then idxEnd = idx
    Next idx

    If idxStart > 0 And idxEnd > 0 Then
        If idxStart > idxEnd Then
            Dim tmp As Long
            tmp = idxStart
            idxStart = idxEnd
            idxEnd = tmp
        End If
        For idx = idxStart To idxEnd
            result.Add wb.Worksheets(idx).Name
        Next idx
    Else
        result.Add startSheet
    End If

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "Expand3DSheetNames", Err
    Resume CleanExit
End Function

Public Function ColNumberToLetters(ByVal colNum As Long) As String
    Dim tracker As Object: Set tracker = Infra_Error.Track("ColNumberToLetters")
    On Error GoTo ErrHandler

    Dim n As Long
    Dim res As String
    n = colNum
    Do While n > 0
        Dim remVal As Long
        remVal = (n - 1) Mod 26
        res = Chr$(65 + remVal) & res
        n = (n - remVal) \ 26
    Loop
    ColNumberToLetters = res

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "ColNumberToLetters", Err
    Resume CleanExit
End Function

Public Function FormatCellA1(ByVal r As Long, ByVal c As Long) As String
    Dim tracker As Object: Set tracker = Infra_Error.Track("FormatCellA1")
    On Error GoTo ErrHandler

    FormatCellA1 = ColNumberToLetters(c) & CStr(r)

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "FormatCellA1", Err
    Resume CleanExit
End Function

' --- Private Scanner Helpers ---

Private Function MaskFormulaStringsAndErrors(ByVal text As String) As String
    Dim n As Long
    n = Len(text)
    If n = 0 Then Exit Function

    Dim buf As String
    buf = text
    Dim inQuote As Boolean
    Dim i As Long
    i = 1

    Do While i <= n
        Dim ch As String
        ch = Mid$(buf, i, 1)
        If ch = """" Then
            Mid$(buf, i, 1) = " "
            inQuote = Not inQuote
            i = i + 1
        ElseIf inQuote Then
            Mid$(buf, i, 1) = " "
            i = i + 1
        ElseIf ch = "#" Then
            ' Mask error constants (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!, #NULL!, #SPILL!)
            Dim j As Long
            j = i + 1
            Do While j <= n
                Dim ec As String
                ec = Mid$(buf, j, 1)
                If ec = "!" Or ec = "?" Then
                    j = j + 1
                    Exit Do
                ElseIf IsIdentContinueChar(ec) Or ec = "/" Then
                    j = j + 1
                Else
                    Exit Do
                End If
            Loop
            Dim k As Long
            For k = i To j - 1
                Mid$(buf, k, 1) = " "
            Next k
            i = j
        Else
            i = i + 1
        End If
    Loop

    MaskFormulaStringsAndErrors = buf
End Function

Private Function HasFunctionToken(ByVal upperFormula As String, ByVal funcName As String) As Boolean
    Dim pos As Long
    Dim fLen As Long
    fLen = Len(funcName)
    pos = InStr(1, upperFormula, funcName & "(", vbBinaryCompare)
    Do While pos > 0
        If pos = 1 Or Not IsIdentContinueChar(Mid$(upperFormula, pos - 1, 1)) Then
            HasFunctionToken = True
            Exit Function
        End If
        pos = InStr(pos + fLen, upperFormula, funcName & "(", vbBinaryCompare)
    Loop
End Function

Private Function ParseQuotedReferenceToken(ByVal text As String, ByVal startIdx As Long, ByVal defaultSheetName As String, ByVal symbols As Object, ByVal refs As Collection, ByVal seen As Object) As Long
    Dim n As Long
    n = Len(text)
    Dim i As Long
    i = startIdx + 1
    Dim rawInside As String

    Do While i <= n
        Dim ch As String
        ch = Mid$(text, i, 1)
        If ch = "'" Then
            If i < n And Mid$(text, i + 1, 1) = "'" Then
                rawInside = rawInside & "'"
                i = i + 2
            Else
                i = i + 1
                Exit Do
            End If
        Else
            rawInside = rawInside & ch
            i = i + 1
        End If
    Loop

    If i > n Or Mid$(text, i, 1) <> "!" Then
        ParseQuotedReferenceToken = i
        Exit Function
    End If

    i = i + 1 ' skip !
    Dim afterBangStart As Long
    afterBangStart = i
    Dim a1End As Long
    Dim addrPart As String
    addrPart = ScanA1AddressAfterPosition(text, afterBangStart, a1End)

    Dim extBook As String
    Dim sheet1 As String
    Dim sheet2 As String
    Dim isExt As Boolean
    ParseSheetDescriptor rawInside, isExt, extBook, sheet1, sheet2

    If addrPart <> vbNullString Then
        AddParsedRef refs, seen, sheet1, sheet2, addrPart, isExt, extBook, vbNullString, "'" & Replace(rawInside, "'", "''") & "'!" & addrPart
        ParseQuotedReferenceToken = a1End
    Else
        ' Might be a sheet-scoped named range (e.g. 'Assumptions'!TaxRate)
        Dim nmEnd As Long
        Dim nmToken As String
        nmToken = ScanIdentifier(text, afterBangStart, nmEnd)
        If nmToken <> vbNullString And Not symbols Is Nothing Then
            ResolveNamedRangeToken nmToken, sheet1, defaultSheetName, symbols, refs, seen
            ParseQuotedReferenceToken = nmEnd
        Else
            ParseQuotedReferenceToken = afterBangStart
        End If
    End If
End Function

Private Function ParseExternalBracketToken(ByVal text As String, ByVal startIdx As Long, ByVal defaultSheetName As String, ByVal refs As Collection, ByVal seen As Object) As Long
    Dim n As Long
    n = Len(text)
    Dim closeBr As Long
    closeBr = InStr(startIdx + 1, text, "]", vbBinaryCompare)
    If closeBr = 0 Then
        ParseExternalBracketToken = startIdx + 1
        Exit Function
    End If

    Dim bangPos As Long
    bangPos = InStr(closeBr + 1, text, "!", vbBinaryCompare)
    If bangPos = 0 Or bangPos - closeBr > 64 Then
        ParseExternalBracketToken = startIdx + 1
        Exit Function
    End If

    Dim extBook As String
    Dim sheetName As String
    extBook = Mid$(text, startIdx + 1, closeBr - startIdx - 1)
    sheetName = Mid$(text, closeBr + 1, bangPos - closeBr - 1)

    Dim a1End As Long
    Dim addrPart As String
    addrPart = ScanA1AddressAfterPosition(text, bangPos + 1, a1End)
    If addrPart <> vbNullString Then
        AddParsedRef refs, seen, sheetName, vbNullString, addrPart, True, extBook, vbNullString, "[" & extBook & "]" & sheetName & "!" & addrPart
        ParseExternalBracketToken = a1End
    Else
        ParseExternalBracketToken = bangPos + 1
    End If
End Function

Private Function ParseIdentifierOrA1Token(ByVal text As String, ByVal startIdx As Long, ByVal defaultSheetName As String, ByVal symbols As Object, ByVal refs As Collection, ByVal seen As Object) As Long
    Dim n As Long
    n = Len(text)

    ' Check for unquoted SheetName!Addr or Sheet1:Sheet2!Addr
    Dim tokEnd As Long
    Dim ident As String
    ident = ScanIdentifier(text, startIdx, tokEnd)

    If tokEnd <= n And Mid$(text, tokEnd, 1) = "!" Then
        Dim bangIdx As Long
        bangIdx = tokEnd
        Dim a1End As Long
        Dim addrPart As String
        addrPart = ScanA1AddressAfterPosition(text, bangIdx + 1, a1End)
        If addrPart <> vbNullString Then
            AddParsedRef refs, seen, ident, vbNullString, addrPart, False, vbNullString, vbNullString, ident & "!" & addrPart
            ParseIdentifierOrA1Token = a1End
        Else
            Dim nmEnd As Long
            Dim nmTok As String
            nmTok = ScanIdentifier(text, bangIdx + 1, nmEnd)
            If nmTok <> vbNullString And Not symbols Is Nothing Then
                ResolveNamedRangeToken nmTok, ident, defaultSheetName, symbols, refs, seen
                ParseIdentifierOrA1Token = nmEnd
            Else
                ParseIdentifierOrA1Token = bangIdx + 1
            End If
        End If
        Exit Function
    End If

    ' Check 3D unquoted Sheet1:Sheet2!Addr
    If tokEnd <= n And Mid$(text, tokEnd, 1) = ":" Then
        Dim tokEnd2 As Long
        Dim ident2 As String
        ident2 = ScanIdentifier(text, tokEnd + 1, tokEnd2)
        If ident2 <> vbNullString And tokEnd2 <= n And Mid$(text, tokEnd2, 1) = "!" Then
            Dim a1End3d As Long
            Dim addr3d As String
            addr3d = ScanA1AddressAfterPosition(text, tokEnd2 + 1, a1End3d)
            If addr3d <> vbNullString Then
                AddParsedRef refs, seen, ident, ident2, addr3d, False, vbNullString, vbNullString, ident & ":" & ident2 & "!" & addr3d
                ParseIdentifierOrA1Token = a1End3d
                Exit Function
            End If
        End If
    End If

    ' Check Structured Table Reference Table1[...]
    If tokEnd <= n And Mid$(text, tokEnd, 1) = "[" Then
        Dim tblClose As Long
        tblClose = ScanMatchingBrackets(text, tokEnd)
        If Not symbols Is Nothing Then
            ResolveTableToken ident, defaultSheetName, symbols, refs, seen
        End If
        ParseIdentifierOrA1Token = tblClose
        Exit Function
    End If

    ' Function call like SUM( -> skip
    If tokEnd <= n And Mid$(text, tokEnd, 1) = "(" Then
        ParseIdentifierOrA1Token = tokEnd + 1
        Exit Function
    End If

    ' Check local A1 cell / range / full-column reference
    Dim localA1End As Long
    Dim localAddr As String
    localAddr = ScanA1AddressAfterPosition(text, startIdx, localA1End)
    If localAddr <> vbNullString Then
        ' Verify not immediately followed by "(" or "!" or "[" or letter/digit
        If localA1End <= n Then
            Dim nextCh As String
            nextCh = Mid$(text, localA1End, 1)
            If nextCh = "(" Or nextCh = "!" Or nextCh = "[" Then
                localAddr = vbNullString
            End If
        End If
    End If

    If localAddr <> vbNullString Then
        AddParsedRef refs, seen, defaultSheetName, vbNullString, localAddr, False, vbNullString, vbNullString, localAddr
        ParseIdentifierOrA1Token = localA1End
        Exit Function
    End If

    ' Otherwise check Named Range
    If Not symbols Is Nothing Then
        ResolveNamedRangeToken ident, defaultSheetName, defaultSheetName, symbols, refs, seen
    End If
    ParseIdentifierOrA1Token = tokEnd
End Function

Private Function ParseDollarOrRowToken(ByVal text As String, ByVal startIdx As Long, ByVal defaultSheetName As String, ByVal refs As Collection, ByVal seen As Object) As Long
    Dim a1End As Long
    Dim addrPart As String
    addrPart = ScanA1AddressAfterPosition(text, startIdx, a1End)
    If addrPart <> vbNullString Then
        AddParsedRef refs, seen, defaultSheetName, vbNullString, addrPart, False, vbNullString, vbNullString, addrPart
        ParseDollarOrRowToken = a1End
    Else
        ParseDollarOrRowToken = startIdx + 1
    End If
End Function

Private Sub ParseSheetDescriptor(ByVal rawInside As String, ByRef isExt As Boolean, ByRef extBook As String, ByRef sheet1 As String, ByRef sheet2 As String)
    isExt = False
    extBook = vbNullString
    sheet1 = vbNullString
    sheet2 = vbNullString

    Dim rest As String
    rest = rawInside
    If Left$(rest, 1) = "[" Then
        Dim closePos As Long
        closePos = InStr(2, rest, "]", vbBinaryCompare)
        If closePos > 0 Then
            isExt = True
            extBook = Mid$(rest, 2, closePos - 2)
            rest = Mid$(rest, closePos + 1)
        End If
    End If

    Dim colonPos As Long
    colonPos = InStr(1, rest, ":", vbBinaryCompare)
    If colonPos > 0 Then
        sheet1 = Left$(rest, colonPos - 1)
        sheet2 = Mid$(rest, colonPos + 1)
    Else
        sheet1 = rest
    End If
End Sub

Private Function ScanA1AddressAfterPosition(ByVal text As String, ByVal startIdx As Long, ByRef endIdx As Long) As String
    Dim n As Long
    n = Len(text)
    If startIdx > n Then Exit Function

    Dim p1End As Long
    Dim part1 As String
    part1 = ScanAddressPart(text, startIdx, p1End)
    If part1 = vbNullString Then Exit Function

    ' Check if part1 is a single cell vs letters-only vs digits-only
    Dim r1 As Long, c1 As Long
    If p1End <= n And Mid$(text, p1End, 1) = ":" Then
        Dim p2End As Long
        Dim part2 As String
        part2 = ScanAddressPart(text, p1End + 1, p2End)
        If part2 <> vbNullString Then
            Dim combined As String
            combined = part1 & ":" & part2
            Dim tr1 As Long, tc1 As Long, tr2 As Long, tc2 As Long
            If TryParseA1Bounds(combined, tr1, tc1, tr2, tc2) Then
                If IsTokenBoundaryAfter(text, p2End) Then
                    endIdx = p2End
                    ScanA1AddressAfterPosition = combined
                    Exit Function
                End If
            End If
        End If
    End If

    ' Single cell only (bare letters like "SUM" or bare digits like "100" are NOT single cells)
    If TryParseSingleCell(UCase$(Replace(part1, "$", vbNullString)), r1, c1) Then
        If IsTokenBoundaryAfter(text, p1End) Then
            endIdx = p1End
            ScanA1AddressAfterPosition = part1
        End If
    End If
End Function

Private Function ScanAddressPart(ByVal text As String, ByVal startIdx As Long, ByRef endIdx As Long) As String
    Dim n As Long
    n = Len(text)
    Dim i As Long
    i = startIdx
    If i > n Then Exit Function

    ' Optional leading $
    If Mid$(text, i, 1) = "$" Then i = i + 1
    If i > n Then Exit Function

    Dim letterStart As Long
    letterStart = i
    Do While i <= n And IsLetterChar(Mid$(text, i, 1)) And (i - letterStart) < 3
        i = i + 1
    Loop
    Dim letterCount As Long
    letterCount = i - letterStart

    If letterCount > 0 Then
        ' After column letters: optional $ + digits
        Dim beforeDollar As Long
        beforeDollar = i
        If i <= n And Mid$(text, i, 1) = "$" Then i = i + 1
        Dim digitStart As Long
        digitStart = i
        Do While i <= n And IsDigitChar(Mid$(text, i, 1))
            i = i + 1
        Loop
        If i = digitStart Then
            ' No row digits; rewind any trailing $ so column-only (e.g. $B:$D) works cleanly
            i = beforeDollar
        End If
        endIdx = i
        ScanAddressPart = Mid$(text, startIdx, i - startIdx)
    Else
        ' Digits-only row reference (e.g. $5:$10)
        Dim rDigitStart As Long
        rDigitStart = i
        Do While i <= n And IsDigitChar(Mid$(text, i, 1))
            i = i + 1
        Loop
        If i > rDigitStart Then
            endIdx = i
            ScanAddressPart = Mid$(text, startIdx, i - startIdx)
        End If
    End If
End Function

Private Function ScanIdentifier(ByVal text As String, ByVal startIdx As Long, ByRef endIdx As Long) As String
    Dim n As Long
    n = Len(text)
    Dim i As Long
    i = startIdx
    If i > n Then
        endIdx = i
        Exit Function
    End If
    If Not IsIdentStartChar(Mid$(text, i, 1)) Then
        endIdx = i
        Exit Function
    End If
    i = i + 1
    Do While i <= n And IsIdentContinueChar(Mid$(text, i, 1))
        i = i + 1
    Loop
    endIdx = i
    ScanIdentifier = Mid$(text, startIdx, i - startIdx)
End Function

Private Function ScanMatchingBrackets(ByVal text As String, ByVal openIdx As Long) As Long
    Dim n As Long
    n = Len(text)
    Dim depth As Long
    Dim i As Long
    depth = 0
    i = openIdx
    Do While i <= n
        Dim ch As String
        ch = Mid$(text, i, 1)
        If ch = "[" Then
            depth = depth + 1
        ElseIf ch = "]" Then
            depth = depth - 1
            If depth <= 0 Then
                ScanMatchingBrackets = i + 1
                Exit Function
            End If
        End If
        i = i + 1
    Loop
    ScanMatchingBrackets = n + 1
End Function

Private Sub ResolveNamedRangeToken(ByVal ident As String, ByVal scopeSheet As String, ByVal defaultSheetName As String, ByVal symbols As Object, ByVal refs As Collection, ByVal seen As Object)
    If Not symbols.Exists("Names") Then Exit Sub
    Dim namesDict As Object
    Set namesDict = symbols("Names")

    Dim refersTo As String
    Dim scopedKey As String
    scopedKey = UCase$(scopeSheet & "!" & ident)
    If namesDict.Exists(scopedKey) Then
        refersTo = CStr(namesDict(scopedKey))
    ElseIf namesDict.Exists("'" & UCase$(scopeSheet) & "'!" & UCase$(ident)) Then
        refersTo = CStr(namesDict("'" & UCase$(scopeSheet) & "'!" & UCase$(ident)))
    ElseIf namesDict.Exists(UCase$(ident)) Then
        refersTo = CStr(namesDict(UCase$(ident)))
    End If

    If refersTo = vbNullString Then Exit Sub

    ' Recursively parse RefersTo without re-resolving names infinitely (pass empty Names dict on nested call)
    Dim emptySymbols As Object
    Set emptySymbols = CreateObject("Scripting.Dictionary")
    Dim innerRefs As Collection
    Set innerRefs = ParseFormulaReferences(refersTo, defaultSheetName, Nothing, emptySymbols)

    Dim innerRef As TraceReference
    For Each innerRef In innerRefs
        innerRef.NamedRangeName = ident
        AddParsedRefObj refs, seen, innerRef
    Next innerRef
End Sub

Private Sub ResolveTableToken(ByVal tableName As String, ByVal defaultSheetName As String, ByVal symbols As Object, ByVal refs As Collection, ByVal seen As Object)
    If Not symbols.Exists("Tables") Then Exit Sub
    Dim tablesDict As Object
    Set tablesDict = symbols("Tables")
    Dim key As String
    key = UCase$(tableName)
    If Not tablesDict.Exists(key) Then Exit Sub

    Dim eqFormula As String
    eqFormula = "=" & CStr(tablesDict(key))
    Dim emptySymbols As Object
    Set emptySymbols = CreateObject("Scripting.Dictionary")
    Dim innerRefs As Collection
    Set innerRefs = ParseFormulaReferences(eqFormula, defaultSheetName, Nothing, emptySymbols)

    Dim innerRef As TraceReference
    For Each innerRef In innerRefs
        innerRef.NamedRangeName = tableName
        AddParsedRefObj refs, seen, innerRef
    Next innerRef
End Sub

Private Sub AddParsedRef(ByVal refs As Collection, ByVal seen As Object, ByVal sheet1 As String, ByVal sheet2 As String, ByVal addrPart As String, ByVal isExt As Boolean, ByVal extBook As String, ByVal namedRange As String, ByVal rawTok As String)
    Dim item As New TraceReference
    item.SheetName = sheet1
    item.EndSheetName = sheet2
    item.AddressText = UCase$(Replace(addrPart, "$", vbNullString))
    item.IsExternal = isExt
    item.ExternalBook = extBook
    item.NamedRangeName = namedRange
    item.RawToken = rawTok

    Dim tr1 As Long, tc1 As Long, tr2 As Long, tc2 As Long
    If TryParseA1Bounds(item.AddressText, tr1, tc1, tr2, tc2) Then
        item.R1 = tr1
        item.C1 = tc1
        item.R2 = tr2
        item.C2 = tc2
        item.HasBounds = True
        item.IsRange = (tr1 <> tr2 Or tc1 <> tc2)
    End If

    AddParsedRefObj refs, seen, item
End Sub

Private Sub AddParsedRefObj(ByVal refs As Collection, ByVal seen As Object, ByVal item As TraceReference)
    Dim key As String
    key = UCase$(item.TargetKey & "|" & item.NamedRangeName)
    If Not seen.Exists(key) Then
        seen.Add key, True
        refs.Add item
    End If
End Sub

Private Function TryParseSingleCell(ByVal token As String, ByRef rowOut As Long, ByRef colOut As Long) As Boolean
    Dim n As Long
    n = Len(token)
    If n < 2 Then Exit Function

    Dim i As Long
    i = 1
    Do While i <= n And IsLetterChar(Mid$(token, i, 1)) And i <= 3
        i = i + 1
    Loop
    If i = 1 Or i > n Then Exit Function

    Dim letters As String
    Dim digits As String
    letters = Left$(token, i - 1)
    digits = Mid$(token, i)
    If Not IsPureDigits(digits) Then Exit Function
    If Len(digits) > 7 Then Exit Function

    Dim cVal As Long
    Dim rVal As Double
    cVal = ColLettersToNumber(letters)
    rVal = Val(digits)
    If cVal >= 1 And cVal <= MAX_EXCEL_COL And rVal >= 1 And rVal <= MAX_EXCEL_ROW Then
        colOut = cVal
        rowOut = CLng(rVal)
        TryParseSingleCell = True
    End If
End Function

Private Sub NormalizeBoundOrder(ByRef r1 As Long, ByRef c1 As Long, ByRef r2 As Long, ByRef c2 As Long)
    Dim tmp As Long
    If r1 > r2 Then tmp = r1: r1 = r2: r2 = tmp
    If c1 > c2 Then tmp = c1: c1 = c2: c2 = tmp
End Sub

Private Function ColLettersToNumber(ByVal letters As String) As Long
    Dim total As Long
    Dim i As Long
    Dim u As String
    u = UCase$(letters)
    For i = 1 To Len(u)
        total = total * 26 + (Asc(Mid$(u, i, 1)) - 64)
    Next i
    ColLettersToNumber = total
End Function

Private Function IsLetterChar(ByVal ch As String) As Boolean
    If ch = vbNullString Then Exit Function
    Dim a As Integer
    a = Asc(ch)
    IsLetterChar = ((a >= 65 And a <= 90) Or (a >= 97 And a <= 122))
End Function

Private Function IsDigitChar(ByVal ch As String) As Boolean
    If ch = vbNullString Then Exit Function
    Dim a As Integer
    a = Asc(ch)
    IsDigitChar = (a >= 48 And a <= 57)
End Function

Private Function IsIdentStartChar(ByVal ch As String) As Boolean
    IsIdentStartChar = IsLetterChar(ch) Or (ch = "_") Or (ch = "\")
End Function

Private Function IsIdentContinueChar(ByVal ch As String) As Boolean
    IsIdentContinueChar = IsLetterChar(ch) Or IsDigitChar(ch) Or (ch = "_") Or (ch = ".")
End Function

Private Function IsPureLetters(ByVal s As String) As Boolean
    If s = vbNullString Or Len(s) > 3 Then Exit Function
    Dim i As Long
    For i = 1 To Len(s)
        If Not IsLetterChar(Mid$(s, i, 1)) Then Exit Function
    Next i
    IsPureLetters = True
End Function

Private Function IsPureDigits(ByVal s As String) As Boolean
    If s = vbNullString Or Len(s) > 7 Then Exit Function
    Dim i As Long
    For i = 1 To Len(s)
        If Not IsDigitChar(Mid$(s, i, 1)) Then Exit Function
    Next i
    IsPureDigits = True
End Function

Private Function IsTokenBoundaryBefore(ByVal text As String, ByVal idx As Long) As Boolean
    If idx <= 1 Then
        IsTokenBoundaryBefore = True
        Exit Function
    End If
    Dim prevCh As String
    prevCh = Mid$(text, idx - 1, 1)
    IsTokenBoundaryBefore = Not (IsLetterChar(prevCh) Or IsDigitChar(prevCh) Or prevCh = "_" Or prevCh = ".")
End Function

Private Function IsTokenBoundaryAfter(ByVal text As String, ByVal afterIdx As Long) As Boolean
    If afterIdx > Len(text) Then
        IsTokenBoundaryAfter = True
        Exit Function
    End If
    Dim nextCh As String
    nextCh = Mid$(text, afterIdx, 1)
    IsTokenBoundaryAfter = Not (IsLetterChar(nextCh) Or IsDigitChar(nextCh) Or nextCh = "_")
End Function
