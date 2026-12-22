Attribute VB_Name = "Infra_FormulaParser"
Option Explicit

' @Module: Infra_FormulaParser
' @Category: Infrastructure
' @Description: Pure formula tokenizer, A1 coordinate parser, Named Range / Table resolver, and range intersection utilities.
' @ManagedBy: BeaverAddin Agent
' @Dependencies: TraceReference, Infra_Error

Private Const MAX_EXCEL_ROW As Long = 1048576
Private Const MAX_EXCEL_COL As Long = 16384

Private m_ColLetters(1 To MAX_EXCEL_COL) As String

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
        Set symbols = BuildWorkbookSymbolMapCore(wb)
    End If

    ParseFormulaReferencesCore trimmed, defaultSheetName, symbols, refs, Nothing

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "ParseFormulaReferences", Err
    Resume CleanExit
End Function

' High-throughput batch parser for Infra_DependencyIndex: runs once per formula area/chunk
' with zero per-cell Track allocations, reusable dictionary, and cached column letters.
Public Function ParseFormulaAreaBatch(ByVal areaFormulas As Variant, ByVal wsName As String, ByVal baseRow As Long, ByVal baseCol As Long, ByVal symbolMap As Object, ByVal maxEntries As Long, ByRef outCount As Long) As Variant
    Dim tracker As Object: Set tracker = Infra_Error.Track("ParseFormulaAreaBatch")
    On Error GoTo ErrHandler

    outCount = 0
    If maxEntries <= 0 Then GoTo CleanExit

    Dim reusableSeen As Object
    Set reusableSeen = CreateObject("Scripting.Dictionary")
    reusableSeen.CompareMode = vbTextCompare

    Dim entries() As Variant
    Dim r As Long, c As Long, fStr As String, addrA1 As String
    Dim parsedRefs As Collection

    If Not IsArray(areaFormulas) Then
        If VarType(areaFormulas) = vbString Then
            fStr = CStr(areaFormulas)
            If Left$(Trim$(fStr), 1) = "=" Then
                ReDim entries(1 To 1)
                addrA1 = FormatCellA1Core(baseRow, baseCol)
                Set parsedRefs = New Collection
                ParseFormulaReferencesCore fStr, wsName, symbolMap, parsedRefs, reusableSeen
                entries(1) = Array(baseRow, baseCol, addrA1, fStr, parsedRefs)
                outCount = 1
                ParseFormulaAreaBatch = entries
            End If
        End If
        GoTo CleanExit
    End If

    Dim rMin As Long, rMax As Long, cMin As Long, cMax As Long
    rMin = LBound(areaFormulas, 1)
    rMax = UBound(areaFormulas, 1)
    cMin = LBound(areaFormulas, 2)
    cMax = UBound(areaFormulas, 2)

    Dim capacity As Long
    capacity = (rMax - rMin + 1) * (cMax - cMin + 1)
    If capacity > maxEntries Then capacity = maxEntries
    If capacity <= 0 Then GoTo CleanExit

    ReDim entries(1 To capacity)

    Dim rIdx As Long, cIdx As Long
    Dim cellVal As Variant
    For rIdx = rMin To rMax
        r = baseRow + rIdx - 1
        For cIdx = cMin To cMax
            cellVal = areaFormulas(rIdx, cIdx)
            If VarType(cellVal) = vbString Then
                fStr = CStr(cellVal)
                If Left$(fStr, 1) = "=" Then
                    c = baseCol + cIdx - 1
                    addrA1 = FormatCellA1Core(r, c)
                    Set parsedRefs = New Collection
                    ParseFormulaReferencesCore fStr, wsName, symbolMap, parsedRefs, reusableSeen
                    outCount = outCount + 1
                    entries(outCount) = Array(r, c, addrA1, fStr, parsedRefs)
                    If outCount >= maxEntries Then GoTo FinalizeArray
                End If
            End If
        Next cIdx
    Next rIdx

FinalizeArray:
    If outCount > 0 Then
        If outCount < capacity Then
            ReDim Preserve entries(1 To outCount)
        End If
        ParseFormulaAreaBatch = entries
    End If

CleanExit:
    Exit Function
ErrHandler:
    If Err.Number = 18 Then Err.Raise 18
    Infra_Error.HandleError "ParseFormulaAreaBatch", Err
    Resume CleanExit
End Function

' Returns Collection of Symbol names (Named Ranges / Tables) whose definition targets (targetSheet, r1..r2, c1..c2).
Public Function FindMatchingSymbolsForTarget(ByVal wb As Workbook, ByVal symbolMap As Object, ByVal targetSheet As String, ByVal r1 As Long, ByVal c1 As Long, ByVal r2 As Long, ByVal c2 As Long) As Collection
    Dim tracker As Object: Set tracker = Infra_Error.Track("FindMatchingSymbolsForTarget")
    On Error GoTo ErrHandler

    Dim matches As New Collection
    Set FindMatchingSymbolsForTarget = matches

    If symbolMap Is Nothing Or targetSheet = vbNullString Then GoTo CleanExit

    Dim seenSym As Object
    Set seenSym = CreateObject("Scripting.Dictionary")
    seenSym.CompareMode = vbTextCompare

    If symbolMap.Exists("Names") Then
        Dim namesDict As Object
        Set namesDict = symbolMap("Names")
        Dim k As Variant
        For Each k In namesDict.Keys
            Dim refFormula As String
            refFormula = CStr(namesDict(k))
            Dim symRefs As New Collection
            ParseFormulaReferencesCore refFormula, targetSheet, Nothing, symRefs, Nothing
            If RefsMatchTarget(wb, symRefs, targetSheet, targetSheet, r1, c1, r2, c2, symbolMap) Then
                Dim bareName As String
                bareName = CStr(k)
                Dim bangPos As Long
                bangPos = InStr(1, bareName, "!", vbBinaryCompare)
                If bangPos > 0 Then bareName = Mid$(bareName, bangPos + 1)
                If bareName <> vbNullString And Not seenSym.Exists(bareName) Then
                    seenSym.Add bareName, True
                    matches.Add bareName
                End If
            End If
        Next k
    End If

    If symbolMap.Exists("Tables") Then
        Dim tablesDict As Object
        Set tablesDict = symbolMap("Tables")
        Dim tk As Variant
        For Each tk In tablesDict.Keys
            Dim tblFormula As String
            tblFormula = "=" & CStr(tablesDict(tk))
            Dim tblRefs As New Collection
            ParseFormulaReferencesCore tblFormula, targetSheet, Nothing, tblRefs, Nothing
            If RefsMatchTarget(wb, tblRefs, targetSheet, targetSheet, r1, c1, r2, c2, symbolMap) Then
                Dim tblName As String
                tblName = CStr(tk)
                If tblName <> vbNullString And Not seenSym.Exists(tblName) Then
                    seenSym.Add tblName, True
                    matches.Add tblName
                End If
            End If
        Next tk
    End If

CleanExit:
    Exit Function
ErrHandler:
    If Err.Number = 18 Then Err.Raise 18
    Infra_Error.HandleError "FindMatchingSymbolsForTarget", Err
    Resume CleanExit
End Function

' Scans one chunk's Formula2 array using fast InStr pre-filtering and parses only candidate formulas.
Public Sub FilterDependentFormulasChunk( _
    ByRef areaFormulas As Variant, _
    ByVal chunkSheet As String, _
    ByVal baseRow As Long, _
    ByVal baseCol As Long, _
    ByVal targetSheet As String, _
    ByVal r1 As Long, _
    ByVal c1 As Long, _
    ByVal r2 As Long, _
    ByVal c2 As Long, _
    ByVal matchingSymbols As Collection, _
    ByVal symbolMap As Object, _
    ByVal wb As Workbook, _
    ByVal seenSources As Object, _
    ByVal outEntries As Collection, _
    Optional ByVal maxResults As Long = 0)

    Dim tracker As Object: Set tracker = Infra_Error.Track("FilterDependentFormulasChunk")
    On Error GoTo ErrHandler

    If maxResults > 0 And outEntries.Count >= maxResults Then GoTo CleanExit

    Dim isSameSheet As Boolean
    isSameSheet = (StrComp(chunkSheet, targetSheet, vbTextCompare) = 0)
    Dim isSingleCell As Boolean
    isSingleCell = (r1 = r2 And c1 = c2)
    Dim rowStr As String
    If isSingleCell Then rowStr = CStr(r1)

    Dim hasSymbols As Boolean
    If Not matchingSymbols Is Nothing Then hasSymbols = (matchingSymbols.Count > 0)

    Dim upperChunkSheet As String
    upperChunkSheet = UCase$(chunkSheet)

    Dim reusableSeen As Object
    Set reusableSeen = CreateObject("Scripting.Dictionary")
    reusableSeen.CompareMode = vbTextCompare

    If Not IsArray(areaFormulas) Then
        Dim singleCellArr(1 To 1, 1 To 1) As Variant
        singleCellArr(1, 1) = areaFormulas
        ScanFormulaArrayForDependents singleCellArr, chunkSheet, upperChunkSheet, baseRow, baseCol, targetSheet, r1, c1, r2, c2, rowStr, isSingleCell, isSameSheet, hasSymbols, matchingSymbols, symbolMap, wb, reusableSeen, seenSources, outEntries, maxResults
    Else
        ScanFormulaArrayForDependents areaFormulas, chunkSheet, upperChunkSheet, baseRow, baseCol, targetSheet, r1, c1, r2, c2, rowStr, isSingleCell, isSameSheet, hasSymbols, matchingSymbols, symbolMap, wb, reusableSeen, seenSources, outEntries, maxResults
    End If

CleanExit:
    Exit Sub
ErrHandler:
    If Err.Number = 18 Then Err.Raise 18
    Infra_Error.HandleError "FilterDependentFormulasChunk", Err
    Resume CleanExit
End Sub

Public Function ContainsVolatileDynamicFunction(ByVal formulaText As String) As Boolean
    Dim tracker As Object: Set tracker = Infra_Error.Track("ContainsVolatileDynamicFunction")
    On Error GoTo ErrHandler

    Dim upperRaw As String
    upperRaw = UCase$(formulaText)
    If InStr(1, upperRaw, "INDIRECT(", vbBinaryCompare) = 0 And InStr(1, upperRaw, "OFFSET(", vbBinaryCompare) = 0 Then
        ContainsVolatileDynamicFunction = False
        GoTo CleanExit
    End If

    Dim workText As String
    workText = UCase$(MaskFormulaStringsAndErrorsCore(formulaText))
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

    Set BuildWorkbookSymbolMap = BuildWorkbookSymbolMapCore(wb)

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "BuildWorkbookSymbolMap", Err
    Resume CleanExit
End Function

Public Function TryParseA1Bounds(ByVal addrText As String, ByRef r1 As Long, ByRef c1 As Long, ByRef r2 As Long, ByRef c2 As Long) As Boolean
    Dim tracker As Object: Set tracker = Infra_Error.Track("TryParseA1Bounds")
    On Error GoTo ErrHandler

    TryParseA1Bounds = TryParseA1BoundsCore(addrText, r1, c1, r2, c2)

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

Public Function Expand3DSheetNames(ByVal wb As Workbook, ByVal startSheet As String, ByVal endSheet As String, Optional ByVal symbolMap As Object = Nothing) As Collection
    Dim tracker As Object: Set tracker = Infra_Error.Track("Expand3DSheetNames")
    On Error GoTo ErrHandler

    Set Expand3DSheetNames = Expand3DSheetNamesCore(wb, startSheet, endSheet, symbolMap)

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "Expand3DSheetNames", Err
    Resume CleanExit
End Function

Public Function ColNumberToLetters(ByVal colNum As Long) As String
    Dim tracker As Object: Set tracker = Infra_Error.Track("ColNumberToLetters")
    On Error GoTo ErrHandler

    ColNumberToLetters = ColNumberToLettersCore(colNum)

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "ColNumberToLetters", Err
    Resume CleanExit
End Function

Public Function FormatCellA1(ByVal r As Long, ByVal c As Long) As String
    Dim tracker As Object: Set tracker = Infra_Error.Track("FormatCellA1")
    On Error GoTo ErrHandler

    FormatCellA1 = FormatCellA1Core(r, c)

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "FormatCellA1", Err
    Resume CleanExit
End Function

' --- Core High-Performance Internal Helpers (Zero Track Overhead) ---

Private Sub ParseFormulaReferencesCore(ByVal formulaText As String, ByVal defaultSheetName As String, ByVal symbols As Object, ByVal refs As Collection, ByVal reusableSeen As Object)
    Dim trimmed As String
    trimmed = Trim$(formulaText)
    If trimmed = vbNullString Then Exit Sub
    If Left$(trimmed, 1) <> "=" Then Exit Sub

    Dim body As String
    body = Mid$(trimmed, 2)
    Dim workText As String
    If InStr(1, body, """", vbBinaryCompare) = 0 And InStr(1, body, "#", vbBinaryCompare) = 0 Then
        workText = body
    Else
        workText = MaskFormulaStringsAndErrorsCore(body)
    End If

    If Not reusableSeen Is Nothing Then
        If reusableSeen.Count > 0 Then reusableSeen.RemoveAll
    End If

    Dim textLen As Long
    textLen = Len(workText)
    Dim i As Long
    i = 1

    Do While i <= textLen
        Dim ch As String
        ch = Mid$(workText, i, 1)
        Dim code As Integer
        code = AscW(ch)

        If code = 39 Then ' "'"
            i = ParseQuotedReferenceToken(workText, i, defaultSheetName, symbols, refs, reusableSeen)
        ElseIf code = 91 Then ' "["
            i = ParseExternalBracketToken(workText, i, defaultSheetName, refs, reusableSeen)
        ElseIf ((code >= 65 And code <= 90) Or (code >= 97 And code <= 122) Or code = 95 Or code = 92) And IsTokenBoundaryBefore(workText, i) Then
            i = ParseIdentifierOrA1Token(workText, i, defaultSheetName, symbols, refs, reusableSeen)
        ElseIf (code = 36 Or (code >= 48 And code <= 57)) And IsTokenBoundaryBefore(workText, i) Then
            i = ParseDollarOrRowToken(workText, i, defaultSheetName, refs, reusableSeen)
        Else
            i = i + 1
        End If
    Loop
End Sub

Private Function BuildWorkbookSymbolMapCore(ByVal wb As Workbook) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    If wb Is Nothing Then
        Set BuildWorkbookSymbolMapCore = dict
        Exit Function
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
    On Error GoTo 0

    Dim tablesDict As Object
    Set tablesDict = CreateObject("Scripting.Dictionary")
    tablesDict.CompareMode = vbTextCompare

    Dim sheetIndexDict As Object
    Set sheetIndexDict = CreateObject("Scripting.Dictionary")
    sheetIndexDict.CompareMode = vbTextCompare

    Dim sheetNamesArr() As String
    Dim wsCount As Long
    wsCount = wb.Worksheets.Count
    If wsCount > 0 Then
        ReDim sheetNamesArr(1 To wsCount)
    End If

    Dim wsIdx As Long
    Dim ws As Worksheet
    Dim wsName As String
    Dim lo As ListObject
    On Error Resume Next
    For wsIdx = 1 To wsCount
        Set ws = wb.Worksheets(wsIdx)
        wsName = ws.Name
        sheetNamesArr(wsIdx) = wsName
        If Not sheetIndexDict.Exists(UCase$(wsName)) Then
            sheetIndexDict.Add UCase$(wsName), wsIdx
        End If

        For Each lo In ws.ListObjects
            If Err.Number = 0 Then
                Dim tblKey As String
                tblKey = UCase$(lo.Name)
                If Not tablesDict.Exists(tblKey) Then
                    Dim loAddr As String
                    loAddr = lo.Range.Address(False, False)
                    tablesDict.Add tblKey, "'" & Replace(wsName, "'", "''") & "'!" & loAddr
                End If
            End If
            Err.Clear
        Next lo
    Next wsIdx
    On Error GoTo 0

    Set dict("Names") = namesDict
    Set dict("Tables") = tablesDict
    Set dict("SheetIndices") = sheetIndexDict
    If wsCount > 0 Then dict("SheetNames") = sheetNamesArr
    Set BuildWorkbookSymbolMapCore = dict
End Function

Private Function Expand3DSheetNamesCore(ByVal wb As Workbook, ByVal startSheet As String, ByVal endSheet As String, Optional ByVal symbolMap As Object = Nothing) As Collection
    Dim result As New Collection
    Set Expand3DSheetNamesCore = result

    If wb Is Nothing Or startSheet = vbNullString Then Exit Function

    If endSheet = vbNullString Or StrComp(startSheet, endSheet, vbTextCompare) = 0 Then
        result.Add startSheet
        Exit Function
    End If

    Dim idxStart As Long
    Dim idxEnd As Long
    Dim idx As Long

    If Not symbolMap Is Nothing Then
        If symbolMap.Exists("SheetIndices") And symbolMap.Exists("SheetNames") Then
            Dim idxDict As Object
            Set idxDict = symbolMap("SheetIndices")
            Dim uStart As String: uStart = UCase$(startSheet)
            Dim uEnd As String: uEnd = UCase$(endSheet)
            If idxDict.Exists(uStart) And idxDict.Exists(uEnd) Then
                idxStart = CLng(idxDict(uStart))
                idxEnd = CLng(idxDict(uEnd))
                If idxStart > idxEnd Then
                    Dim tmpIdx As Long
                    tmpIdx = idxStart: idxStart = idxEnd: idxEnd = tmpIdx
                End If
                Dim shArr As Variant
                shArr = symbolMap("SheetNames")
                For idx = idxStart To idxEnd
                    result.Add CStr(shArr(idx))
                Next idx
                Exit Function
            End If
        End If
    End If

    For idx = 1 To wb.Worksheets.Count
        Dim wsName As String
        wsName = wb.Worksheets(idx).Name
        If StrComp(wsName, startSheet, vbTextCompare) = 0 Then idxStart = idx
        If StrComp(wsName, endSheet, vbTextCompare) = 0 Then idxEnd = idx
    Next idx

    If idxStart > 0 And idxEnd > 0 Then
        If idxStart > idxEnd Then
            Dim tmp As Long
            tmp = idxStart: idxStart = idxEnd: idxEnd = tmp
        End If
        For idx = idxStart To idxEnd
            result.Add wb.Worksheets(idx).Name
        Next idx
    Else
        result.Add startSheet
    End If
End Function

Private Function ColNumberToLettersCore(ByVal colNum As Long) As String
    If colNum >= 1 And colNum <= MAX_EXCEL_COL Then
        If m_ColLetters(colNum) <> vbNullString Then
            ColNumberToLettersCore = m_ColLetters(colNum)
            Exit Function
        End If
    End If

    Dim n As Long
    Dim res As String
    n = colNum
    Do While n > 0
        Dim remVal As Long
        remVal = (n - 1) Mod 26
        res = Chr$(65 + remVal) & res
        n = (n - remVal) \ 26
    Loop

    If colNum >= 1 And colNum <= MAX_EXCEL_COL Then
        m_ColLetters(colNum) = res
    End If
    ColNumberToLettersCore = res
End Function

Private Function FormatCellA1Core(ByVal r As Long, ByVal c As Long) As String
    FormatCellA1Core = ColNumberToLettersCore(c) & CStr(r)
End Function

Private Function TryParseA1BoundsCore(ByVal addrText As String, ByRef r1 As Long, ByRef c1 As Long, ByRef r2 As Long, ByRef c2 As Long) As Boolean
    Dim clean As String
    clean = UCase$(Replace(Trim$(addrText), "$", vbNullString))
    If clean = vbNullString Then Exit Function

    Dim colonPos As Long
    colonPos = InStr(1, clean, ":", vbBinaryCompare)

    If colonPos = 0 Then
        If TryParseSingleCellCore(clean, r1, c1) Then
            r2 = r1
            c2 = c1
            TryParseA1BoundsCore = True
        End If
    Else
        Dim leftPart As String
        Dim rightPart As String
        leftPart = Left$(clean, colonPos - 1)
        rightPart = Mid$(clean, colonPos + 1)

        If TryParseSingleCellCore(leftPart, r1, c1) And TryParseSingleCellCore(rightPart, r2, c2) Then
            NormalizeBoundOrder r1, c1, r2, c2
            TryParseA1BoundsCore = True
        ElseIf IsPureLetters(leftPart) And IsPureLetters(rightPart) Then
            c1 = ColLettersToNumber(leftPart)
            c2 = ColLettersToNumber(rightPart)
            If c1 >= 1 And c1 <= MAX_EXCEL_COL And c2 >= 1 And c2 <= MAX_EXCEL_COL Then
                r1 = 1
                r2 = MAX_EXCEL_ROW
                NormalizeBoundOrder r1, c1, r2, c2
                TryParseA1BoundsCore = True
            End If
        ElseIf IsPureDigits(leftPart) And IsPureDigits(rightPart) Then
            r1 = CLng(Val(leftPart))
            r2 = CLng(Val(rightPart))
            If r1 >= 1 And r1 <= MAX_EXCEL_ROW And r2 >= 1 And r2 <= MAX_EXCEL_ROW Then
                c1 = 1
                c2 = MAX_EXCEL_COL
                NormalizeBoundOrder r1, c1, r2, c2
                TryParseA1BoundsCore = True
            End If
        End If
    End If
End Function

' --- Private Scanner Helpers ---

Private Function MaskFormulaStringsAndErrorsCore(ByVal text As String) As String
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

    MaskFormulaStringsAndErrorsCore = buf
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

    i = i + 1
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

    If tokEnd <= n And Mid$(text, tokEnd, 1) = "[" Then
        Dim tblClose As Long
        tblClose = ScanMatchingBrackets(text, tokEnd)
        If Not symbols Is Nothing Then
            ResolveTableToken ident, defaultSheetName, symbols, refs, seen
        End If
        ParseIdentifierOrA1Token = tblClose
        Exit Function
    End If

    If tokEnd <= n And Mid$(text, tokEnd, 1) = "(" Then
        ParseIdentifierOrA1Token = tokEnd + 1
        Exit Function
    End If

    Dim localA1End As Long
    Dim localAddr As String
    localAddr = ScanA1AddressAfterPosition(text, startIdx, localA1End)
    If localAddr <> vbNullString Then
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

    Dim r1 As Long, c1 As Long
    If p1End <= n And Mid$(text, p1End, 1) = ":" Then
        Dim p2End As Long
        Dim part2 As String
        part2 = ScanAddressPart(text, p1End + 1, p2End)
        If part2 <> vbNullString Then
            Dim combined As String
            combined = part1 & ":" & part2
            Dim tr1 As Long, tc1 As Long, tr2 As Long, tc2 As Long
            If TryParseA1BoundsCore(combined, tr1, tc1, tr2, tc2) Then
                If IsTokenBoundaryAfter(text, p2End) Then
                    endIdx = p2End
                    ScanA1AddressAfterPosition = combined
                    Exit Function
                End If
            End If
        End If
    End If

    If TryParseSingleCellCore(UCase$(Replace(part1, "$", vbNullString)), r1, c1) Then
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

    If Mid$(text, i, 1) = "$" Then i = i + 1
    If i > n Then Exit Function

    Dim letterStart As Long
    letterStart = i
    Do While i <= n And (i - letterStart) < 3
        Dim lc As Integer
        lc = AscW(Mid$(text, i, 1))
        If (lc >= 65 And lc <= 90) Or (lc >= 97 And lc <= 122) Then
            i = i + 1
        Else
            Exit Do
        End If
    Loop
    Dim letterCount As Long
    letterCount = i - letterStart

    If letterCount > 0 Then
        Dim beforeDollar As Long
        beforeDollar = i
        If i <= n And Mid$(text, i, 1) = "$" Then i = i + 1
        Dim digitStart As Long
        digitStart = i
        Do While i <= n
            Dim dc As Integer
            dc = AscW(Mid$(text, i, 1))
            If dc >= 48 And dc <= 57 Then
                i = i + 1
            Else
                Exit Do
            End If
        Loop
        If i = digitStart Then
            i = beforeDollar
        End If
        endIdx = i
        ScanAddressPart = Mid$(text, startIdx, i - startIdx)
    Else
        Dim rDigitStart As Long
        rDigitStart = i
        Do While i <= n
            Dim rc As Integer
            rc = AscW(Mid$(text, i, 1))
            If rc >= 48 And rc <= 57 Then
                i = i + 1
            Else
                Exit Do
            End If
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
    Dim sc As Integer
    sc = AscW(Mid$(text, i, 1))
    If Not ((sc >= 65 And sc <= 90) Or (sc >= 97 And sc <= 122) Or sc = 95 Or sc = 92) Then
        endIdx = i
        Exit Function
    End If
    i = i + 1
    Do While i <= n
        Dim cc As Integer
        cc = AscW(Mid$(text, i, 1))
        If (cc >= 65 And cc <= 90) Or (cc >= 97 And cc <= 122) Or (cc >= 48 And cc <= 57) Or cc = 95 Or cc = 46 Then
            i = i + 1
        Else
            Exit Do
        End If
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

    Dim innerRefs As New Collection
    ParseFormulaReferencesCore refersTo, defaultSheetName, Nothing, innerRefs, Nothing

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
    Dim innerRefs As New Collection
    ParseFormulaReferencesCore eqFormula, defaultSheetName, Nothing, innerRefs, Nothing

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
    If TryParseA1BoundsCore(item.AddressText, tr1, tc1, tr2, tc2) Then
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

    ' Fast linear dedup for small reference counts (95%+ of formulas have <= 6 refs)
    If refs.Count <= 6 Then
        Dim existing As TraceReference
        For Each existing In refs
            If StrComp(existing.TargetKey & "|" & existing.NamedRangeName, key, vbTextCompare) = 0 Then
                Exit Sub
            End If
        Next existing
        refs.Add item
        Exit Sub
    End If

    If seen Is Nothing Then
        Dim cur As TraceReference
        For Each cur In refs
            If StrComp(cur.TargetKey & "|" & cur.NamedRangeName, key, vbTextCompare) = 0 Then
                Exit Sub
            End If
        Next cur
        refs.Add item
    Else
        If seen.Count = 0 Then
            Dim seed As TraceReference
            For Each seed In refs
                Dim seedKey As String
                seedKey = UCase$(seed.TargetKey & "|" & seed.NamedRangeName)
                If Not seen.Exists(seedKey) Then seen.Add seedKey, True
            Next seed
        End If
        If Not seen.Exists(key) Then
            seen.Add key, True
            refs.Add item
        End If
    End If
End Sub

Private Function TryParseSingleCellCore(ByVal token As String, ByRef rowOut As Long, ByRef colOut As Long) As Boolean
    Dim n As Long
    n = Len(token)
    If n < 2 Then Exit Function

    Dim i As Long
    i = 1
    Do While i <= n And i <= 3
        Dim lc As Integer
        lc = AscW(Mid$(token, i, 1))
        If (lc >= 65 And lc <= 90) Or (lc >= 97 And lc <= 122) Then
            i = i + 1
        Else
            Exit Do
        End If
    Loop
    If i = 1 Or i > n Then Exit Function

    Dim letters As String
    Dim digits As String
    letters = Left$(token, i - 1)
    digits = Mid$(token, i)
    If Not IsPureDigits(digits) Then Exit Function

    Dim cVal As Long
    Dim rVal As Double
    cVal = ColLettersToNumber(letters)
    rVal = Val(digits)
    If cVal >= 1 And cVal <= MAX_EXCEL_COL And rVal >= 1 And rVal <= MAX_EXCEL_ROW Then
        colOut = cVal
        rowOut = CLng(rVal)
        TryParseSingleCellCore = True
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
    a = AscW(ch)
    IsLetterChar = ((a >= 65 And a <= 90) Or (a >= 97 And a <= 122))
End Function

Private Function IsDigitChar(ByVal ch As String) As Boolean
    If ch = vbNullString Then Exit Function
    Dim a As Integer
    a = AscW(ch)
    IsDigitChar = (a >= 48 And a <= 57)
End Function

Private Function IsIdentContinueChar(ByVal ch As String) As Boolean
    If ch = vbNullString Then Exit Function
    Dim a As Integer
    a = AscW(ch)
    IsIdentContinueChar = ((a >= 65 And a <= 90) Or (a >= 97 And a <= 122) Or (a >= 48 And a <= 57) Or a = 95 Or a = 46)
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
    Dim a As Integer
    a = AscW(Mid$(text, idx - 1, 1))
    IsTokenBoundaryBefore = Not ((a >= 65 And a <= 90) Or (a >= 97 And a <= 122) Or (a >= 48 And a <= 57) Or a = 95 Or a = 46)
End Function

Private Function IsTokenBoundaryAfter(ByVal text As String, ByVal afterIdx As Long) As Boolean
    If afterIdx > Len(text) Then
        IsTokenBoundaryAfter = True
        Exit Function
    End If
    Dim a As Integer
    a = AscW(Mid$(text, afterIdx, 1))
    IsTokenBoundaryAfter = Not ((a >= 65 And a <= 90) Or (a >= 97 And a <= 122) Or (a >= 48 And a <= 57) Or a = 95)
End Function

Private Sub ScanFormulaArrayForDependents( _
    ByRef areaFormulas As Variant, _
    ByVal chunkSheet As String, _
    ByVal upperChunkSheet As String, _
    ByVal baseRow As Long, _
    ByVal baseCol As Long, _
    ByVal targetSheet As String, _
    ByVal r1 As Long, _
    ByVal c1 As Long, _
    ByVal r2 As Long, _
    ByVal c2 As Long, _
    ByVal rowStr As String, _
    ByVal isSingleCell As Boolean, _
    ByVal isSameSheet As Boolean, _
    ByVal hasSymbols As Boolean, _
    ByVal matchingSymbols As Collection, _
    ByVal symbolMap As Object, _
    ByVal wb As Workbook, _
    ByVal reusableSeen As Object, _
    ByVal seenSources As Object, _
    ByVal outEntries As Collection, _
    ByVal maxResults As Long)

    Dim rMin As Long, rMax As Long, cMin As Long, cMax As Long
    rMin = LBound(areaFormulas, 1)
    rMax = UBound(areaFormulas, 1)
    cMin = LBound(areaFormulas, 2)
    cMax = UBound(areaFormulas, 2)

    Dim rIdx As Long, cIdx As Long
    Dim absR As Long, absC As Long
    Dim cellVal As Variant
    Dim fStr As String
    Dim maybeMatch As Boolean
    Dim bangPos As Long, colonPos As Long
    Dim symItem As Variant
    Dim srcKey As String
    Dim parsedRefs As Collection

    For rIdx = rMin To rMax
        absR = baseRow + rIdx - 1
        For cIdx = cMin To cMax
            cellVal = areaFormulas(rIdx, cIdx)
            If VarType(cellVal) = vbString Then
                fStr = CStr(cellVal)
                If Left$(fStr, 1) = "=" Then
                    maybeMatch = False
                    If isSameSheet Then
                        If isSingleCell Then
                            If InStr(1, fStr, rowStr, vbBinaryCompare) > 0 Or InStr(1, fStr, ":", vbBinaryCompare) > 0 Then
                                maybeMatch = True
                            End If
                        Else
                            maybeMatch = True
                        End If
                    Else
                        ' Cross-sheet and 3D references always contain "!"; skip same-sheet formulas in one binary scan.
                        bangPos = InStr(1, fStr, "!", vbBinaryCompare)
                        If bangPos > 0 Then
                            If InStr(1, fStr, targetSheet, vbTextCompare) > 0 Then
                                maybeMatch = FastCrossSheetRefMaybeOverlaps(fStr, targetSheet, r1, c1, r2, c2)
                            Else
                                colonPos = InStr(1, fStr, ":", vbBinaryCompare)
                                If colonPos > 0 And colonPos < bangPos Then
                                    If Not isSingleCell Or InStr(1, fStr, rowStr, vbBinaryCompare) > 0 Or InStr(bangPos + 1, fStr, ":", vbBinaryCompare) > 0 Then
                                        maybeMatch = True
                                    End If
                                End If
                            End If
                        End If
                    End If

                    If Not maybeMatch And hasSymbols Then
                        For Each symItem In matchingSymbols
                            If InStr(1, fStr, CStr(symItem), vbTextCompare) > 0 Then
                                maybeMatch = True
                                Exit For
                            End If
                        Next symItem
                    End If

                    If maybeMatch Then
                        absC = baseCol + cIdx - 1
                        srcKey = upperChunkSheet & "!" & CStr(absR) & "," & CStr(absC)
                        If Not seenSources.Exists(srcKey) Then
                            Set parsedRefs = New Collection
                            ParseFormulaReferencesCore fStr, chunkSheet, symbolMap, parsedRefs, reusableSeen
                            If RefsMatchTarget(wb, parsedRefs, chunkSheet, targetSheet, r1, c1, r2, c2, symbolMap) Then
                                seenSources.Add srcKey, True
                                outEntries.Add Array(chunkSheet, absR, absC, FormatCellA1Core(absR, absC), fStr, parsedRefs)
                                If maxResults > 0 Then
                                    If outEntries.Count >= maxResults Then Exit Sub
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        Next cIdx
    Next rIdx
End Sub

Private Function FastCrossSheetRefMaybeOverlaps( _
    ByRef fStr As String, _
    ByVal targetSheet As String, _
    ByVal r1 As Long, _
    ByVal c1 As Long, _
    ByVal r2 As Long, _
    ByVal c2 As Long) As Boolean

    If InStr(1, targetSheet, "'", vbBinaryCompare) > 0 Then
        FastCrossSheetRefMaybeOverlaps = True
        Exit Function
    End If

    Dim firstBang As Long, firstColon As Long
    firstBang = InStr(1, fStr, "!", vbBinaryCompare)
    firstColon = InStr(1, fStr, ":", vbBinaryCompare)
    If firstColon > 0 And firstColon < firstBang Then
        FastCrossSheetRefMaybeOverlaps = True
        Exit Function
    End If

    Dim fLen As Long, tLen As Long
    fLen = Len(fStr)
    tLen = Len(targetSheet)

    Dim pos As Long
    pos = InStr(1, fStr, targetSheet, vbTextCompare)
    Do While pos > 0
        Dim afterIdx As Long
        afterIdx = pos + tLen
        Dim bangAt As Long
        bangAt = 0

        If afterIdx <= fLen Then
            Dim chAfter As Integer
            chAfter = AscW(Mid$(fStr, afterIdx, 1))
            If chAfter = 33 Then ' "!"
                bangAt = afterIdx
            ElseIf chAfter = 39 And afterIdx + 1 <= fLen Then ' "'" followed by "!"
                If AscW(Mid$(fStr, afterIdx + 1, 1)) = 33 Then
                    bangAt = afterIdx + 1
                End If
            ElseIf chAfter = 58 Then ' ":" 3D sheet span
                FastCrossSheetRefMaybeOverlaps = True
                Exit Function
            End If
        End If

        If bangAt = 0 And pos > 1 Then
            If AscW(Mid$(fStr, pos - 1, 1)) = 58 Then
                FastCrossSheetRefMaybeOverlaps = True
                Exit Function
            End If
        End If

        If bangAt > 0 Then
            Dim pr1 As Long, pc1 As Long, pr2 As Long, pc2 As Long, nextIdx As Long
            If Not FastTryParseA1BoundsAfterBang(fStr, bangAt + 1, fLen, pr1, pc1, pr2, pc2, nextIdx) Then
                FastCrossSheetRefMaybeOverlaps = True
                Exit Function
            End If
            If pr1 <= r2 And pr2 >= r1 And pc1 <= c2 And pc2 >= c1 Then
                FastCrossSheetRefMaybeOverlaps = True
                Exit Function
            End If
            pos = InStr(nextIdx, fStr, targetSheet, vbTextCompare)
        Else
            pos = InStr(afterIdx, fStr, targetSheet, vbTextCompare)
        End If
    Loop
End Function

Private Function FastTryParseA1BoundsAfterBang( _
    ByRef fStr As String, _
    ByVal startIdx As Long, _
    ByVal fLen As Long, _
    ByRef pr1 As Long, _
    ByRef pc1 As Long, _
    ByRef pr2 As Long, _
    ByRef pc2 As Long, _
    ByRef nextIdx As Long) As Boolean

    Dim c1Val As Long, r1Val As Long, idx1 As Long
    If Not FastParseA1Endpoint(fStr, startIdx, fLen, c1Val, r1Val, idx1) Then Exit Function

    Dim isRangeColon As Boolean
    If idx1 <= fLen Then
        isRangeColon = (AscW(Mid$(fStr, idx1, 1)) = 58) ' ":"
    End If

    If isRangeColon Then
        Dim c2Val As Long, r2Val As Long, idx2 As Long
        If Not FastParseA1Endpoint(fStr, idx1 + 1, fLen, c2Val, r2Val, idx2) Then Exit Function

        If c1Val > 0 And r1Val > 0 And c2Val > 0 And r2Val > 0 Then
            pr1 = r1Val: pc1 = c1Val: pr2 = r2Val: pc2 = c2Val
        ElseIf c1Val > 0 And r1Val = 0 And c2Val > 0 And r2Val = 0 Then
            pr1 = 1: pr2 = MAX_EXCEL_ROW: pc1 = c1Val: pc2 = c2Val
        ElseIf c1Val = 0 And r1Val > 0 And c2Val = 0 And r2Val > 0 Then
            pc1 = 1: pc2 = MAX_EXCEL_COL: pr1 = r1Val: pr2 = r2Val
        Else
            Exit Function
        End If

        NormalizeBoundOrder pr1, pc1, pr2, pc2
        nextIdx = idx2
    Else
        If c1Val <= 0 Or r1Val <= 0 Then Exit Function
        pr1 = r1Val: pr2 = r1Val: pc1 = c1Val: pc2 = c1Val
        nextIdx = idx1
    End If

    If nextIdx <= fLen Then
        Dim tailCode As Integer
        tailCode = AscW(Mid$(fStr, nextIdx, 1))
        If (tailCode >= 65 And tailCode <= 90) Or (tailCode >= 97 And tailCode <= 122) Or _
           (tailCode >= 48 And tailCode <= 57) Or tailCode = 95 Or tailCode = 46 Or _
           tailCode = 58 Or tailCode = 33 Or tailCode = 91 Or tailCode = 35 Then
            Exit Function
        End If
    End If

    FastTryParseA1BoundsAfterBang = True
End Function

Private Function FastParseA1Endpoint( _
    ByRef fStr As String, _
    ByVal startIdx As Long, _
    ByVal fLen As Long, _
    ByRef outCol As Long, _
    ByRef outRow As Long, _
    ByRef outNextIdx As Long) As Boolean

    Dim idx As Long
    idx = startIdx
    If idx > fLen Then Exit Function

    Dim chCode As Integer
    If AscW(Mid$(fStr, idx, 1)) = 36 Then idx = idx + 1
    If idx > fLen Then Exit Function

    Dim colAcc As Long, colLen As Long
    Do While idx <= fLen
        chCode = AscW(Mid$(fStr, idx, 1))
        If (chCode >= 65 And chCode <= 90) Or (chCode >= 97 And chCode <= 122) Then
            colLen = colLen + 1
            If colLen > 3 Then Exit Function
            colAcc = colAcc * 26 + ((chCode And &HDF) - 64)
            idx = idx + 1
        Else
            Exit Do
        End If
    Loop
    If colAcc > MAX_EXCEL_COL Then Exit Function

    If idx <= fLen And colLen > 0 Then
        If AscW(Mid$(fStr, idx, 1)) = 36 Then
            If idx + 1 > fLen Then Exit Function
            Dim nextDigitCode As Integer
            nextDigitCode = AscW(Mid$(fStr, idx + 1, 1))
            If nextDigitCode < 48 Or nextDigitCode > 57 Then Exit Function
            idx = idx + 1
        End If
    End If

    Dim rowAcc As Long, rowLen As Long
    Do While idx <= fLen
        chCode = AscW(Mid$(fStr, idx, 1))
        If chCode >= 48 And chCode <= 57 Then
            rowLen = rowLen + 1
            If rowLen > 7 Then Exit Function
            rowAcc = rowAcc * 10 + (chCode - 48)
            idx = idx + 1
        Else
            Exit Do
        End If
    Loop
    If rowAcc > MAX_EXCEL_ROW Or (rowLen > 0 And rowAcc <= 0) Then Exit Function
    If colLen = 0 And rowLen = 0 Then Exit Function

    outCol = colAcc
    outRow = rowAcc
    outNextIdx = idx
    FastParseA1Endpoint = True
End Function

Private Function RefsMatchTarget(ByVal wb As Workbook, ByVal parsedRefs As Collection, ByVal sourceSheet As String, ByVal targetSheet As String, ByVal r1 As Long, ByVal c1 As Long, ByVal r2 As Long, ByVal c2 As Long, ByVal symbolMap As Object) As Boolean
    If parsedRefs Is Nothing Then Exit Function
    Dim refObj As TraceReference
    For Each refObj In parsedRefs
        If Not refObj.IsExternal And refObj.HasBounds Then
            If refObj.R1 <= r2 And refObj.R2 >= r1 And refObj.C1 <= c2 And refObj.C2 >= c1 Then
                If refObj.EndSheetName <> vbNullString Then
                    Dim spanSheets As Collection
                    Set spanSheets = Expand3DSheetNamesCore(wb, refObj.SheetName, refObj.EndSheetName, symbolMap)
                    Dim shName As Variant
                    For Each shName In spanSheets
                        If StrComp(CStr(shName), targetSheet, vbTextCompare) = 0 Then
                            RefsMatchTarget = True
                            Exit Function
                        End If
                    Next shName
                Else
                    Dim refSheet As String
                    refSheet = IIf(refObj.SheetName <> vbNullString, refObj.SheetName, sourceSheet)
                    If StrComp(refSheet, targetSheet, vbTextCompare) = 0 Then
                        RefsMatchTarget = True
                        Exit Function
                    End If
                End If
            End If
        End If
    Next refObj
End Function
