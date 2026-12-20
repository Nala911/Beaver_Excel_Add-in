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
' @Description: In-memory workbook formula & dependency index for instant cross-sheet precedent and dependent lookups.
' @ManagedBy: BeaverAddin Agent
' @Dependencies: TraceReference, Infra_FormulaParser, Infra_Progress, Infra_Error

Private m_IsBuilt As Boolean
Private m_WorkbookName As String
Private m_WorkbookFullName As String
Private m_SheetCount As Long
Private m_FormulaCount As Long
Private m_BuiltAtText As String

' Key: UCase(SheetName) & "!" & r & "," & c -> Array(sheetName, row, col, addrA1, formulaText, parsedRefsCollection)
Private m_FormulaEntries As Object
' Key: UCase(TargetSheet) & "!" & r & "," & c -> Collection of SourceKey strings
Private m_ExactCellDeps As Object
' Key: UCase(TargetSheet) -> Collection of Array(SourceKey, r1, c1, r2, c2)
Private m_RangeDepsBySheet As Object
' Cached symbol map (Names & ListObjects)
Private m_SymbolMap As Object

Private Sub Class_Initialize()
    ResetStorage
End Sub

Public Property Get IsBuilt() As Boolean
    IsBuilt = m_IsBuilt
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
    On Error GoTo ErrHandler

    ResetStorage
    If wb Is Nothing Then GoTo CleanExit

    m_WorkbookName = wb.Name
    m_WorkbookFullName = SafeWorkbookFullName(wb)
    Set m_SymbolMap = Infra_FormulaParser.BuildWorkbookSymbolMap(wb)

    Dim wsCount As Long
    wsCount = wb.Worksheets.Count
    m_SheetCount = wsCount

    Dim progressStarted As Boolean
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
                Exit For
            End If
        End If

        IndexWorksheet wb, ws
    Next sheetIdx

    m_BuiltAtText = Format$(Now, "hh:nn:ss")
    m_IsBuilt = True

CleanExit:
    If progressStarted Then Infra_Progress.EndProgress
    Exit Sub
ErrHandler:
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
    End If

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

Public Function GetDirectDependentEntries(ByVal targetSheetName As String, ByVal r1 As Long, ByVal c1 As Long, ByVal r2 As Long, ByVal c2 As Long) As Collection
    Dim tracker As Object: Set tracker = Infra_Error.Track("GetDirectDependentEntries")
    On Error GoTo ErrHandler

    Dim result As New Collection
    Set GetDirectDependentEntries = result

    If Not m_IsBuilt Or targetSheetName = vbNullString Then GoTo CleanExit

    Dim seenSources As Object
    Set seenSources = CreateObject("Scripting.Dictionary")
    seenSources.CompareMode = vbTextCompare

    Dim upperSheet As String
    upperSheet = UCase$(targetSheetName)

    ' 1. Fast exact cell lookups (exact map when querying a single cell, or all cells in a small target range)
    Dim totalTargetCells As Double
    totalTargetCells = CDbl(r2 - r1 + 1) * CDbl(c2 - c1 + 1)
    If totalTargetCells <= 2500# Then
        Dim rr As Long, cc As Long
        For rr = r1 To r2
            For cc = c1 To c2
                Dim cellKey As String
                cellKey = MakeCellKey(targetSheetName, rr, cc)
                If m_ExactCellDeps.Exists(cellKey) Then
                    Dim depKeys As Collection
                    Set depKeys = m_ExactCellDeps(cellKey)
                    Dim sk As Variant
                    For Each sk In depKeys
                        AddDependentEntryIfNew CStr(sk), seenSources, result
                    Next sk
                End If
            Next cc
        Next rr
    Else
        ' Target is a very large range (e.g. full column): scan all indexed formulas referencing this sheet
        Dim srcKey As Variant
        For Each srcKey In m_ExactCellDeps.Keys
            If Left$(CStr(srcKey), Len(upperSheet) + 1) = upperSheet & "!" Then
                Dim rcPart As String
                rcPart = Mid$(CStr(srcKey), Len(upperSheet) + 2)
                Dim commaPos As Long
                commaPos = InStr(1, rcPart, ",", vbBinaryCompare)
                If commaPos > 0 Then
                    Dim er As Long, ec As Long
                    er = CLng(Val(Left$(rcPart, commaPos - 1)))
                    ec = CLng(Val(Mid$(rcPart, commaPos + 1)))
                    If er >= r1 And er <= r2 And ec >= c1 And ec <= c2 Then
                        Dim bigDeps As Collection
                        Set bigDeps = m_ExactCellDeps(CStr(srcKey))
                        Dim bsk As Variant
                        For Each bsk In bigDeps
                            AddDependentEntryIfNew CStr(bsk), seenSources, result
                        Next bsk
                    End If
                End If
            End If
        Next srcKey
    End If

    ' 2. Multi-cell range references targeting targetSheetName (e.g. =SUM(Revenue!C5:C50))
    If m_RangeDepsBySheet.Exists(upperSheet) Then
        Dim rangeList As Collection
        Set rangeList = m_RangeDepsBySheet(upperSheet)
        Dim item As Variant
        For Each item In rangeList
            If Infra_FormulaParser.RangesIntersect(r1, c1, r2, c2, CLng(item(1)), CLng(item(2)), CLng(item(3)), CLng(item(4))) Then
                AddDependentEntryIfNew CStr(item(0)), seenSources, result
            End If
        Next item
    End If

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "GetDirectDependentEntries", Err
    Resume CleanExit
End Function

' --- Private Helpers ---

Private Sub ResetStorage()
    m_IsBuilt = False
    m_WorkbookName = vbNullString
    m_WorkbookFullName = vbNullString
    m_SheetCount = 0
    m_FormulaCount = 0
    m_BuiltAtText = vbNullString

    Set m_FormulaEntries = CreateObject("Scripting.Dictionary")
    m_FormulaEntries.CompareMode = vbTextCompare

    Set m_ExactCellDeps = CreateObject("Scripting.Dictionary")
    m_ExactCellDeps.CompareMode = vbTextCompare

    Set m_RangeDepsBySheet = CreateObject("Scripting.Dictionary")
    m_RangeDepsBySheet.CompareMode = vbTextCompare

    Set m_SymbolMap = Nothing
End Sub

Private Sub IndexWorksheet(ByVal wb As Workbook, ByVal ws As Worksheet)
    Dim formulaRange As Range
    On Error Resume Next
    If ws.UsedRange.Cells.CountLarge = 1 Then
        If ws.UsedRange.HasFormula Then Set formulaRange = ws.UsedRange
    Else
        Set formulaRange = ws.Cells.SpecialCells(xlCellTypeFormulas)
    End If
    On Error GoTo 0

    If formulaRange Is Nothing Then Exit Sub

    Dim area As Range
    For Each area In formulaRange.Areas
        Dim baseRow As Long
        Dim baseCol As Long
        baseRow = area.Row
        baseCol = area.Column

        If area.Cells.CountLarge = 1 Then
            Dim singleVal As Variant
            singleVal = area.Formula2
            If VarType(singleVal) = vbString Then
                RecordFormulaCell wb, ws.Name, baseRow, baseCol, CStr(singleVal)
            End If
        Else
            Dim fArr As Variant
            fArr = area.Formula2
            If IsArray(fArr) Then
                Dim rIdx As Long, cIdx As Long
                Dim rMin As Long, rMax As Long, cMin As Long, cMax As Long
                rMin = LBound(fArr, 1)
                rMax = UBound(fArr, 1)
                cMin = LBound(fArr, 2)
                cMax = UBound(fArr, 2)
                For rIdx = rMin To rMax
                    For cIdx = cMin To cMax
                        Dim cellVal As Variant
                        cellVal = fArr(rIdx, cIdx)
                        If VarType(cellVal) = vbString Then
                            Dim fStr As String
                            fStr = CStr(cellVal)
                            If Left$(fStr, 1) = "=" Then
                                RecordFormulaCell wb, ws.Name, baseRow + rIdx - 1, baseCol + cIdx - 1, fStr
                            End If
                        End If
                    Next cIdx
                Next rIdx
            End If
        End If
    Next area
End Sub

Private Sub RecordFormulaCell(ByVal wb As Workbook, ByVal wsName As String, ByVal r As Long, ByVal c As Long, ByVal formulaStr As String)
    If Left$(Trim$(formulaStr), 1) <> "=" Then Exit Sub

    Dim srcKey As String
    srcKey = MakeCellKey(wsName, r, c)
    Dim addrA1 As String
    addrA1 = Infra_FormulaParser.FormatCellA1(r, c)

    Dim parsedRefs As Collection
    Set parsedRefs = Infra_FormulaParser.ParseFormulaReferences(formulaStr, wsName, wb, m_SymbolMap)

    Dim entry As Variant
    entry = Array(wsName, r, c, addrA1, formulaStr, parsedRefs)
    SetOrReplace m_FormulaEntries, srcKey, entry
    m_FormulaCount = m_FormulaCount + 1

    ' Register reverse edges
    Dim refObj As TraceReference
    For Each refObj In parsedRefs
        If Not refObj.IsExternal And refObj.HasBounds Then
            Dim targetSheets As Collection
            If refObj.EndSheetName <> vbNullString Then
                Set targetSheets = Infra_FormulaParser.Expand3DSheetNames(wb, refObj.SheetName, refObj.EndSheetName)
            Else
                Set targetSheets = New Collection
                If refObj.SheetName <> vbNullString Then
                    targetSheets.Add refObj.SheetName
                Else
                    targetSheets.Add wsName
                End If
            End If

            Dim shName As Variant
            For Each shName In targetSheets
                RegisterReverseEdge CStr(shName), refObj.R1, refObj.C1, refObj.R2, refObj.C2, srcKey
            Next shName
        End If
    Next refObj
End Sub

Private Sub RegisterReverseEdge(ByVal targetSheet As String, ByVal r1 As Long, ByVal c1 As Long, ByVal r2 As Long, ByVal c2 As Long, ByVal srcKey As String)
    If r1 = r2 And c1 = c2 Then
        Dim exactKey As String
        exactKey = MakeCellKey(targetSheet, r1, c1)
        If Not m_ExactCellDeps.Exists(exactKey) Then
            Dim colNew As New Collection
            m_ExactCellDeps.Add exactKey, colNew
        End If
        m_ExactCellDeps(exactKey).Add srcKey
    Else
        Dim upperSheet As String
        upperSheet = UCase$(targetSheet)
        If Not m_RangeDepsBySheet.Exists(upperSheet) Then
            Dim rangeCol As New Collection
            m_RangeDepsBySheet.Add upperSheet, rangeCol
        End If
        m_RangeDepsBySheet(upperSheet).Add Array(srcKey, r1, c1, r2, c2)
    End If
End Sub

Private Sub AddDependentEntryIfNew(ByVal srcKey As String, ByVal seenSources As Object, ByVal outCol As Collection)
    If seenSources.Exists(srcKey) Then Exit Sub
    If Not m_FormulaEntries.Exists(srcKey) Then Exit Sub
    seenSources.Add srcKey, True
    outCol.Add m_FormulaEntries(srcKey)
End Sub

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
