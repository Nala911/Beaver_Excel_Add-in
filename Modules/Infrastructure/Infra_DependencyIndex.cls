VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Infra_DependencyIndex"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' @Module: Infra_DependencyIndex
' @Category: Infrastructure
' @Description: High-speed lazy-parsed workbook formula snapshot & pre-filtered cross-sheet dependency index.
' @ManagedBy: BeaverAddin Agent
' @Dependencies: TraceReference, Infra_FormulaParser, Infra_Progress, Infra_AppStateGuard, Infra_Diagnostics, Infra_Error

Private Const MAX_INDEXED_FORMULAS As Long = 300000
Private Const CHUNK_CELL_TARGET As Long = 50000

Private m_IsBuilt As Boolean
Private m_IsPartial As Boolean
Private m_WasCancelled As Boolean
Private m_Workbook As Workbook
Private m_WorkbookName As String
Private m_WorkbookFullName As String
Private m_SheetCount As Long
Private m_FormulaCount As Long
Private m_BuiltAtText As String

' Raw formula array chunks per sheet: Key = UCase(SheetName) -> Collection of Array(wsName, r1, c1, r2, c2, fArr)
Private m_SheetChunks As Object
' Ordered sheet keys so GetDirectDependentEntries iterates deterministically
Private m_SheetKeys As Collection
' Lazy cache of parsed formula entries: Key = UCase(SheetName) & "!" & r & "," & c -> Array(wsName, r, c, addrA1, formulaStr, parsedRefs)
Private m_FormulaEntries As Object
' Memoized dependent query results: Key = UCase(TargetSheet) & "!" & r1 & "," & c1 & ":" & r2 & "," & c2 -> Collection of entry arrays
Private m_DepQueryCache As Object
' Memoized boolean has-dependent checks: Key = UCase(TargetSheet) & "!" & r1 & "," & c1 & ":" & r2 & "," & c2 -> Boolean
Private m_HasDepCache As Object
' Cached symbol map (Names, Tables, SheetIndices, SheetNames)
Private m_SymbolMap As Object

Private Sub Class_Initialize()
    ResetStorage
End Sub

Public Property Get IsBuilt() As Boolean
    IsBuilt = m_IsBuilt
End Property

Public Property Get IsPartial() As Boolean
    IsPartial = m_IsPartial
End Property

Public Property Get WasCancelled() As Boolean
    WasCancelled = m_WasCancelled
End Property

Public Property Get IndexedWorkbookName() As String
    IndexedWorkbookName = m_WorkbookName
End Property

Public Property Get IndexedSheetCount() As Long
    IndexedSheetCount = m_SheetCount
End Property

Public Property Get IndexedFormulaCount() As Long
    IndexedFormulaCount = m_FormulaCount
End Property

Public Property Get BuiltAtText() As String
    BuiltAtText = m_BuiltAtText
End Property

Public Sub Invalidate()
    Dim tracker As Object: Set tracker = Infra_Error.Track("Invalidate")
    On Error GoTo ErrHandler

    ResetStorage

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "Invalidate", Err
    Resume CleanExit
End Sub

Public Sub EnsureIndexed(ByVal wb As Workbook, Optional ByVal silentProgress As Boolean = True)
    Dim tracker As Object: Set tracker = Infra_Error.Track("EnsureIndexed")
    On Error GoTo ErrHandler

    If wb Is Nothing Then GoTo CleanExit

    Dim wbKey As String
    wbKey = SafeWorkbookFullName(wb)

    If m_IsBuilt And StrComp(m_WorkbookName, wb.Name, vbTextCompare) = 0 And StrComp(m_WorkbookFullName, wbKey, vbTextCompare) = 0 Then
        GoTo CleanExit
    End If

    BuildIndex wb, silentProgress

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "EnsureIndexed", Err
    Resume CleanExit
End Sub

Public Sub BuildIndex(ByVal wb As Workbook, Optional ByVal silentProgress As Boolean = True)
    Dim tracker As Object: Set tracker = Infra_Error.Track("BuildIndex")
    Dim guard As New Infra_AppStateGuard
    Dim origCancelKey As XlEnableCancelKey
    Dim changedCancelKey As Boolean
    Dim progressStarted As Boolean
    Dim isTestRunning As Boolean

    On Error GoTo ErrHandler

    ResetStorage
    If wb Is Nothing Then GoTo CleanExit

    guard.ApplySilent

    On Error Resume Next
    isTestRunning = Test_Runner.IsRunning
    On Error GoTo ErrHandler

    If Application.Visible And Not isTestRunning Then
        On Error Resume Next
        origCancelKey = Application.EnableCancelKey
        Application.EnableCancelKey = xlErrorHandler
        If Err.Number = 0 Then changedCancelKey = True
        Err.Clear
        On Error GoTo ErrHandler
    End If

    Set m_Workbook = wb
    m_WorkbookName = wb.Name
    m_WorkbookFullName = SafeWorkbookFullName(wb)
    Set m_SymbolMap = Infra_FormulaParser.BuildWorkbookSymbolMap(wb)

    Dim wsCount As Long
    wsCount = wb.Worksheets.Count
    m_SheetCount = wsCount

    If Not silentProgress And wsCount > 0 Then
        Infra_Progress.StartProgress "Indexing Model...", wsCount
        progressStarted = True
    End If

    Dim sheetIdx As Long
    For sheetIdx = 1 To wsCount
        Dim ws As Worksheet
        Set ws = wb.Worksheets(sheetIdx)

        If progressStarted Then
            If Not Infra_Progress.YieldIfDue(sheetIdx) Then
                m_WasCancelled = True
                m_IsPartial = True
                Exit For
            End If
        End If

        SnapshotWorksheetFormulas ws
        If m_WasCancelled Or m_IsPartial Then Exit For
    Next sheetIdx

    m_BuiltAtText = Format$(Now, "hh:nn:ss")
    m_IsBuilt = True

CleanExit:
    On Error Resume Next
    If changedCancelKey Then Application.EnableCancelKey = origCancelKey
    If progressStarted Then Infra_Progress.EndProgress
    On Error GoTo 0
    Exit Sub

ErrHandler:
    If Err.Number = 18 Then
        Err.Clear
        m_WasCancelled = True
        m_IsPartial = True
        m_BuiltAtText = Format$(Now, "hh:nn:ss")
        m_IsBuilt = True
        Resume CleanExit
    End If
    m_IsBuilt = False
    Infra_Error.HandleError "BuildIndex", Err
    Resume CleanExit
End Sub

Public Function GetFormulaEntry(ByVal sheetName As String, ByVal r As Long, ByVal c As Long) As Variant
    Dim tracker As Object: Set tracker = Infra_Error.Track("GetFormulaEntry")
    On Error GoTo ErrHandler

    If Not m_IsBuilt Or m_FormulaEntries Is Nothing Then GoTo CleanExit
    Dim key As String
    key = MakeCellKey(sheetName, r, c)
    If m_FormulaEntries.Exists(key) Then
        GetFormulaEntry = m_FormulaEntries(key)
        GoTo CleanExit
    End If

    ' Lazy lookup inside raw sheet chunks and parse on demand
    Dim upperSheet As String
    upperSheet = UCase$(sheetName)
    If Not m_SheetChunks.Exists(upperSheet) Then GoTo CleanExit

    Dim chunks As Collection
    Set chunks = m_SheetChunks(upperSheet)
    Dim ch As Variant
    For Each ch In chunks
        Dim r1 As Long, c1 As Long, r2 As Long, c2 As Long
        r1 = CLng(ch(1)): c1 = CLng(ch(2))
        r2 = CLng(ch(3)): c2 = CLng(ch(4))
        If r >= r1 And r <= r2 And c >= c1 And c <= c2 Then
            Dim fArr As Variant
            fArr = ch(5)
            Dim rawVal As Variant
            If IsArray(fArr) Then
                rawVal = fArr(r - r1 + 1, c - c1 + 1)
            Else
                rawVal = fArr
            End If
            If VarType(rawVal) = vbString Then
                Dim fStr As String
                fStr = CStr(rawVal)
                If Left$(fStr, 1) = "=" Then
                    Dim addrA1 As String
                    addrA1 = Infra_FormulaParser.FormatCellA1(r, c)
                    Dim parsedRefs As Collection
                    Set parsedRefs = Infra_FormulaParser.ParseFormulaReferences(fStr, CStr(ch(0)), m_Workbook, m_SymbolMap)
                    Dim entry As Variant
                    entry = Array(CStr(ch(0)), r, c, addrA1, fStr, parsedRefs)
                    SetOrReplace m_FormulaEntries, key, entry
                    GetFormulaEntry = entry
                End If
            End If
            Exit For
        End If
    Next ch

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "GetFormulaEntry", Err
    Resume CleanExit
End Function

Public Function GetDirectPrecedentRefsForCell(ByVal wb As Workbook, ByVal sheetName As String, ByVal r As Long, ByVal c As Long, Optional ByVal formulaOverride As String = vbNullString) As Collection
    Dim tracker As Object: Set tracker = Infra_Error.Track("GetDirectPrecedentRefsForCell")
    On Error GoTo ErrHandler

    Dim cached As Variant
    cached = GetFormulaEntry(sheetName, r, c)
    If Not IsEmpty(cached) Then
        Set GetDirectPrecedentRefsForCell = cached(5)
        GoTo CleanExit
    End If

    If formulaOverride <> vbNullString And Left$(Trim$(formulaOverride), 1) = "=" Then
        Set GetDirectPrecedentRefsForCell = Infra_FormulaParser.ParseFormulaReferences(formulaOverride, sheetName, wb, m_SymbolMap)
    Else
        Set GetDirectPrecedentRefsForCell = New Collection
    End If

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "GetDirectPrecedentRefsForCell", Err
    Resume CleanExit
End Function

Public Function HasDirectDependent( _
    ByVal targetSheetName As String, _
    ByVal r1 As Long, _
    ByVal c1 As Long, _
    ByVal r2 As Long, _
    ByVal c2 As Long, _
    Optional ByVal timeBudgetSeconds As Double = 0.5) As Boolean

    Dim tracker As Object: Set tracker = Infra_Error.Track("HasDirectDependent")
    On Error GoTo ErrHandler

    If Not m_IsBuilt Or targetSheetName = vbNullString Then GoTo CleanExit

    Dim baseKey As String
    baseKey = UCase$(targetSheetName) & "!" & CStr(r1) & "," & CStr(c1) & ":" & CStr(r2) & "," & CStr(c2)

    If Not m_HasDepCache Is Nothing Then
        If m_HasDepCache.Exists(baseKey) Then
            HasDirectDependent = CBool(m_HasDepCache(baseKey))
            GoTo CleanExit
        End If
    End If

    If Not m_DepQueryCache Is Nothing Then
        If m_DepQueryCache.Exists(baseKey) Then
            HasDirectDependent = (m_DepQueryCache(baseKey).Count > 0)
            SetOrReplace m_HasDepCache, baseKey, HasDirectDependent
            GoTo CleanExit
        End If
    End If

    ' 1ms native Excel C++ check for same-sheet dependents before cross-sheet scanning
    Dim wsTarget As Worksheet
    Set wsTarget = TryGetWorksheet(m_Workbook, targetSheetName)
    If Not wsTarget Is Nothing Then
        If HasSameSheetNativeDependent(wsTarget, r1, c1, r2, c2) Then
            HasDirectDependent = True
            SetOrReplace m_HasDepCache, baseKey, True
            GoTo CleanExit
        End If
    End If

    Dim deps As Collection
    Set deps = GetDirectDependentEntries(targetSheetName, r1, c1, r2, c2, 1, timeBudgetSeconds)
    HasDirectDependent = (deps.Count > 0)
    If HasDirectDependent Or Not m_IsPartial Then
        SetOrReplace m_HasDepCache, baseKey, HasDirectDependent
    End If

CleanExit:
    Exit Function
ErrHandler:
    If Err.Number = 18 Then
        Err.Clear
        m_WasCancelled = True
        m_IsPartial = True
        Resume CleanExit
    End If
    Infra_Error.HandleError "HasDirectDependent", Err
    Resume CleanExit
End Function

Public Function GetDirectDependentEntries( _
    ByVal targetSheetName As String, _
    ByVal r1 As Long, _
    ByVal c1 As Long, _
    ByVal r2 As Long, _
    ByVal c2 As Long, _
    Optional ByVal maxResults As Long = 0, _
    Optional ByVal timeBudgetSeconds As Double = 0#) As Collection

    Dim tracker As Object: Set tracker = Infra_Error.Track("GetDirectDependentEntries")
    Dim origCancelKey As XlEnableCancelKey
    Dim changedCancelKey As Boolean
    Dim isTestRunning As Boolean
    On Error GoTo ErrHandler

    Dim result As New Collection
    Set GetDirectDependentEntries = result

    If Not m_IsBuilt Or targetSheetName = vbNullString Then GoTo CleanExit

    Dim baseKey As String
    baseKey = UCase$(targetSheetName) & "!" & CStr(r1) & "," & CStr(c1) & ":" & CStr(r2) & "," & CStr(c2)
    Dim queryKey As String
    If maxResults > 0 Then
        queryKey = baseKey & "#" & CStr(maxResults)
    Else
        queryKey = baseKey
    End If

    If m_DepQueryCache.Exists(baseKey) Then
        Set GetDirectDependentEntries = m_DepQueryCache(baseKey)
        GoTo CleanExit
    ElseIf maxResults > 0 And m_DepQueryCache.Exists(queryKey) Then
        Set GetDirectDependentEntries = m_DepQueryCache(queryKey)
        GoTo CleanExit
    End If

    On Error Resume Next
    isTestRunning = Test_Runner.IsRunning
    On Error GoTo ErrHandler

    If Application.Visible And Not isTestRunning Then
        On Error Resume Next
        origCancelKey = Application.EnableCancelKey
        Application.EnableCancelKey = xlErrorHandler
        If Err.Number = 0 Then changedCancelKey = True
        Err.Clear
        On Error GoTo ErrHandler
    End If

    Dim startTick As Double
    startTick = Timer

    Dim matchingSymbols As Collection
    Set matchingSymbols = Infra_FormulaParser.FindMatchingSymbolsForTarget(m_Workbook, m_SymbolMap, targetSheetName, r1, c1, r2, c2)

    Dim seenSources As Object
    Set seenSources = CreateObject("Scripting.Dictionary")
    seenSources.CompareMode = vbTextCompare

    ' Fast native C++ lookup for same-sheet dependents avoids parsing thousands of local formulas
    Dim wsTarget As Worksheet
    Set wsTarget = TryGetWorksheet(m_Workbook, targetSheetName)
    Dim skipSameSheetScan As Boolean
    If Not wsTarget Is Nothing Then
        skipSameSheetScan = TryCollectSameSheetNativeDependents(wsTarget, targetSheetName, r1, c1, r2, c2, matchingSymbols, seenSources, result, maxResults)
    End If

    Dim timedOut As Boolean
    Dim sheetStep As Long
    sheetStep = 0

    If maxResults = 0 Or result.Count < maxResults Then
        Dim shKey As Variant
        For Each shKey In m_SheetKeys
            If skipSameSheetScan And StrComp(CStr(shKey), targetSheetName, vbTextCompare) = 0 Then
                GoTo NextSheet
            End If

            If m_SheetChunks.Exists(CStr(shKey)) Then
                Dim chunks As Collection
                Set chunks = m_SheetChunks(CStr(shKey))
                Dim ch As Variant
                For Each ch In chunks
                    sheetStep = sheetStep + 1
                    If Application.Visible And Not isTestRunning Then
                        If Not Infra_Progress.YieldIfDue(sheetStep) Then
                            m_WasCancelled = True
                            m_IsPartial = True
                            GoTo FinishQuery
                        End If
                    End If

                    If timeBudgetSeconds > 0# Then
                        If Infra_Diagnostics.TimerElapsedSeconds(startTick) >= timeBudgetSeconds Then
                            timedOut = True
                            m_IsPartial = True
                            Infra_Diagnostics.LogWarning "GetDirectDependentEntries", "Dependent scan reached time budget (" & CStr(timeBudgetSeconds) & "s) on " & baseKey
                            GoTo FinishQuery
                        End If
                    End If

                    Dim chunkArr As Variant
                    chunkArr = ch(5)
                    Infra_FormulaParser.FilterDependentFormulasChunk _
                        chunkArr, CStr(ch(0)), CLng(ch(1)), CLng(ch(2)), _
                        targetSheetName, r1, c1, r2, c2, _
                        matchingSymbols, m_SymbolMap, m_Workbook, seenSources, result, maxResults

                    If maxResults > 0 And result.Count >= maxResults Then GoTo FinishQuery
                Next ch
            End If
NextSheet:
        Next shKey
    End If

FinishQuery:
    ' Memoize discovered entries
    Dim item As Variant
    For Each item In result
        Dim eKey As String
        eKey = MakeCellKey(CStr(item(0)), CLng(item(1)), CLng(item(2)))
        If Not m_FormulaEntries.Exists(eKey) Then
            m_FormulaEntries.Add eKey, item
        End If
    Next item

    If Not m_WasCancelled And Not timedOut Then
        Dim isComplete As Boolean
        isComplete = (maxResults = 0 Or result.Count < maxResults)
        If isComplete Then
            If Not m_DepQueryCache.Exists(baseKey) Then m_DepQueryCache.Add baseKey, result
            SetOrReplace m_HasDepCache, baseKey, (result.Count > 0)
        Else
            If Not m_DepQueryCache.Exists(queryKey) Then m_DepQueryCache.Add queryKey, result
            If result.Count > 0 Then SetOrReplace m_HasDepCache, baseKey, True
        End If
    End If

CleanExit:
    On Error Resume Next
    If changedCancelKey Then Application.EnableCancelKey = origCancelKey
    On Error GoTo 0
    Exit Function

ErrHandler:
    If Err.Number = 18 Then
        Err.Clear
        m_WasCancelled = True
        m_IsPartial = True
        Resume CleanExit
    End If
    Infra_Error.HandleError "GetDirectDependentEntries", Err
    Resume CleanExit
End Function

' --- Private Helpers ---

Private Sub ResetStorage()
    m_IsBuilt = False
    m_IsPartial = False
    m_WasCancelled = False
    Set m_Workbook = Nothing
    m_WorkbookName = vbNullString
    m_WorkbookFullName = vbNullString
    m_SheetCount = 0
    m_FormulaCount = 0
    m_BuiltAtText = vbNullString

    Set m_SheetChunks = CreateObject("Scripting.Dictionary")
    m_SheetChunks.CompareMode = vbTextCompare

    Set m_SheetKeys = New Collection

    Set m_FormulaEntries = CreateObject("Scripting.Dictionary")
    m_FormulaEntries.CompareMode = vbTextCompare

    Set m_DepQueryCache = CreateObject("Scripting.Dictionary")
    m_DepQueryCache.CompareMode = vbTextCompare

    Set m_HasDepCache = CreateObject("Scripting.Dictionary")
    m_HasDepCache.CompareMode = vbTextCompare

    Set m_SymbolMap = Nothing
End Sub

Private Function TryGetWorksheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    If wb Is Nothing Or sheetName = vbNullString Then Exit Function
    On Error Resume Next
    Set TryGetWorksheet = wb.Worksheets(sheetName)
    Err.Clear
    On Error GoTo 0
End Function

Private Function HasSameSheetNativeDependent(ByVal wsTarget As Worksheet, ByVal r1 As Long, ByVal c1 As Long, ByVal r2 As Long, ByVal c2 As Long) As Boolean
    On Error Resume Next
    If Not wsTarget.EnableCalculation Then
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    Dim depRng As Range
    Set depRng = wsTarget.Range(wsTarget.Cells(r1, c1), wsTarget.Cells(r2, c2)).DirectDependents
    HasSameSheetNativeDependent = (Err.Number = 0 And Not depRng Is Nothing)
    Err.Clear
    On Error GoTo 0
End Function

Private Function TryCollectSameSheetNativeDependents( _
    ByVal wsTarget As Worksheet, _
    ByVal targetSheetName As String, _
    ByVal r1 As Long, _
    ByVal c1 As Long, _
    ByVal r2 As Long, _
    ByVal c2 As Long, _
    ByVal matchingSymbols As Collection, _
    ByVal seenSources As Object, _
    ByVal outEntries As Collection, _
    ByVal maxResults As Long) As Boolean

    Dim calcEnabled As Boolean
    Dim depRng As Range
    Dim nativeErr As Long

    On Error Resume Next
    calcEnabled = wsTarget.EnableCalculation
    If Not calcEnabled Then
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    Set depRng = wsTarget.Range(wsTarget.Cells(r1, c1), wsTarget.Cells(r2, c2)).DirectDependents
    nativeErr = Err.Number
    Err.Clear
    On Error GoTo 0

    If nativeErr = 1004 Then
        ' No same-sheet dependents exist in Excel's dependency tree
        Dim symCount As Long
        If Not matchingSymbols Is Nothing Then symCount = matchingSymbols.Count
        TryCollectSameSheetNativeDependents = (symCount = 0)
        Exit Function
    ElseIf nativeErr <> 0 Or depRng Is Nothing Then
        Exit Function
    End If

    Dim upperTargetSheet As String
    upperTargetSheet = UCase$(targetSheetName)

    Dim area As Range
    For Each area In depRng.Areas
        Dim baseR As Long, baseC As Long
        baseR = area.Row
        baseC = area.Column

        Dim areaVal As Variant
        areaVal = area.Formula2

        If Not IsArray(areaVal) Then
            AppendNativeDependentCell areaVal, targetSheetName, upperTargetSheet, baseR, baseC, seenSources, outEntries
            If maxResults > 0 And outEntries.Count >= maxResults Then
                TryCollectSameSheetNativeDependents = True
                Exit Function
            End If
        Else
            Dim rIdx As Long, cIdx As Long
            For rIdx = LBound(areaVal, 1) To UBound(areaVal, 1)
                For cIdx = LBound(areaVal, 2) To UBound(areaVal, 2)
                    AppendNativeDependentCell areaVal(rIdx, cIdx), targetSheetName, upperTargetSheet, baseR + rIdx - 1, baseC + cIdx - 1, seenSources, outEntries
                    If maxResults > 0 And outEntries.Count >= maxResults Then
                        TryCollectSameSheetNativeDependents = True
                        Exit Function
                    End If
                Next cIdx
            Next rIdx
        End If
    Next area

    TryCollectSameSheetNativeDependents = True
End Function

Private Sub AppendNativeDependentCell( _
    ByVal cellVal As Variant, _
    ByVal targetSheetName As String, _
    ByVal upperTargetSheet As String, _
    ByVal absR As Long, _
    ByVal absC As Long, _
    ByVal seenSources As Object, _
    ByVal outEntries As Collection)

    If VarType(cellVal) <> vbString Then Exit Sub
    Dim fStr As String
    fStr = CStr(cellVal)
    If Left$(fStr, 1) <> "=" Then Exit Sub

    Dim srcKey As String
    srcKey = upperTargetSheet & "!" & CStr(absR) & "," & CStr(absC)
    If seenSources.Exists(srcKey) Then Exit Sub

    Dim parsedRefs As Collection
    Set parsedRefs = Infra_FormulaParser.ParseFormulaReferences(fStr, targetSheetName, m_Workbook, m_SymbolMap)
    seenSources.Add srcKey, True
    outEntries.Add Array(targetSheetName, absR, absC, Infra_FormulaParser.FormatCellA1(absR, absC), fStr, parsedRefs)
End Sub

Private Sub SnapshotWorksheetFormulas(ByVal ws As Worksheet)
    Dim formulaRange As Range
    Dim usedFallback As Boolean

    On Error Resume Next
    If ws.UsedRange.Cells.CountLarge = 1 Then
        If ws.UsedRange.HasFormula Then Set formulaRange = ws.UsedRange
    Else
        Set formulaRange = ws.Cells.SpecialCells(xlCellTypeFormulas)
        If Err.Number <> 0 Then
            Err.Clear
            ' If SpecialCells fails (e.g. >8192 discontiguous areas), fall back to bounded UsedRange
            If ws.UsedRange.Cells.CountLarge <= 200000 Then
                Set formulaRange = ws.UsedRange
                usedFallback = True
            End If
        End If
    End If
    On Error GoTo 0

    If formulaRange Is Nothing Then Exit Sub

    Dim wsName As String
    wsName = ws.Name
    Dim upperWsName As String
    upperWsName = UCase$(wsName)

    Dim chunks As New Collection
    m_SheetChunks.Add upperWsName, chunks
    m_SheetKeys.Add upperWsName

    Dim area As Range
    For Each area In formulaRange.Areas
        Dim areaRows As Long
        Dim areaCols As Long
        Dim baseRow As Long
        Dim baseCol As Long
        areaRows = area.Rows.Count
        areaCols = area.Columns.Count
        baseRow = area.Row
        baseCol = area.Column

        Dim rowOffset As Long
        rowOffset = 0
        Do While rowOffset < areaRows
            If m_FormulaCount >= MAX_INDEXED_FORMULAS Then
                m_IsPartial = True
                Exit Sub
            End If

            Dim sliceRows As Long
            sliceRows = CHUNK_CELL_TARGET \ areaCols
            If sliceRows < 1 Then sliceRows = 1
            If rowOffset + sliceRows > areaRows Then
                sliceRows = areaRows - rowOffset
            End If

            Dim sliceRange As Range
            If rowOffset = 0 And sliceRows = areaRows Then
                Set sliceRange = area
            Else
                Set sliceRange = ws.Range(ws.Cells(baseRow + rowOffset, baseCol), ws.Cells(baseRow + rowOffset + sliceRows - 1, baseCol + areaCols - 1))
            End If

            Dim fArr As Variant
            fArr = sliceRange.Formula2

            Dim r1 As Long, c1 As Long, r2 As Long, c2 As Long
            r1 = baseRow + rowOffset
            c1 = baseCol
            r2 = r1 + sliceRows - 1
            c2 = c1 + areaCols - 1

            chunks.Add Array(wsName, r1, c1, r2, c2, fArr)

            If usedFallback Then
                m_FormulaCount = m_FormulaCount + CountFormulaStrings(fArr)
            Else
                m_FormulaCount = m_FormulaCount + (sliceRows * areaCols)
            End If

            rowOffset = rowOffset + sliceRows
        Loop
    Next area
End Sub

Private Function CountFormulaStrings(ByVal fArr As Variant) As Long
    If Not IsArray(fArr) Then
        If VarType(fArr) = vbString Then
            If Left$(CStr(fArr), 1) = "=" Then CountFormulaStrings = 1
        End If
        Exit Function
    End If

    Dim r As Long, c As Long
    Dim v As Variant
    For r = LBound(fArr, 1) To UBound(fArr, 1)
        For c = LBound(fArr, 2) To UBound(fArr, 2)
            v = fArr(r, c)
            If VarType(v) = vbString Then
                If Left$(CStr(v), 1) = "=" Then CountFormulaStrings = CountFormulaStrings + 1
            End If
        Next c
    Next r
End Function

Private Sub SetOrReplace(ByVal dict As Object, ByVal key As String, ByVal val As Variant)
    If dict.Exists(key) Then
        dict(key) = val
    Else
        dict.Add key, val
    End If
End Sub

Private Function MakeCellKey(ByVal sheetName As String, ByVal r As Long, ByVal c As Long) As String
    MakeCellKey = UCase$(sheetName) & "!" & CStr(r) & "," & CStr(c)
End Function

Private Function SafeWorkbookFullName(ByVal wb As Workbook) As String
    On Error Resume Next
    SafeWorkbookFullName = wb.FullName
    If SafeWorkbookFullName = vbNullString Then SafeWorkbookFullName = wb.Name
    On Error GoTo 0
End Function
