VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Infra_FormulaTracer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' @Module: Infra_FormulaTracer
' @Category: Infrastructure
' @Description: Builds lazy multi-level Precedent/Dependent trees, auto-detects financial model labels, manages navigation history, and handles reversible cell highlights.
' @ManagedBy: BeaverAddin Agent
' @Dependencies: TraceTreeNode, TraceReference, Infra_FormulaParser, Infra_DependencyIndex, Infra_Progress, Infra_Diagnostics, Infra_Error

Private m_Index As Infra_DependencyIndex
Private m_Workbook As Workbook
Private m_RootNode As TraceTreeNode
Private m_NodeLookup As Object
Private m_NextNodeSeq As Long

' History stack of Variant Arrays: Array(WorkbookName, SheetName, AddressText, Direction)
Private m_History As Collection
Private m_HistoryPos As Long

' Highlight restoration snapshot
Private m_HighlightedRange As Range
Private m_HighlightSnapshots As Collection

Private Sub Class_Initialize()
    Set m_Index = New Infra_DependencyIndex
    Set m_NodeLookup = CreateObject("Scripting.Dictionary")
    m_NodeLookup.CompareMode = vbTextCompare
    Set m_History = New Collection
    m_HistoryPos = 0
    Set m_HighlightSnapshots = New Collection
End Sub

Public Property Get DependencyIndex() As Infra_DependencyIndex
    Set DependencyIndex = m_Index
End Property

Public Property Get CurrentRoot() As TraceTreeNode
    Set CurrentRoot = m_RootNode
End Property

Public Property Get CanGoBack() As Boolean
    CanGoBack = (m_HistoryPos > 1)
End Property

Public Property Get CanGoForward() As Boolean
    CanGoForward = (m_HistoryPos > 0 And m_HistoryPos < m_History.Count)
End Property

Public Property Get CanReturnToStart() As Boolean
    CanReturnToStart = (m_History.Count > 1 And m_HistoryPos > 1)
End Property

Public Sub RefreshIndex(ByVal wb As Workbook, Optional ByVal silentProgress As Boolean = True)
    Dim tracker As Object: Set tracker = Infra_Error.Track("RefreshIndex")
    On Error GoTo ErrHandler

    Set m_Workbook = wb
    If Not wb Is Nothing Then
        m_Index.BuildIndex wb, silentProgress
    End If

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "RefreshIndex", Err
    Resume CleanExit
End Sub

Public Function StartTrace(ByVal wb As Workbook, ByVal targetRange As Range, ByVal direction As String, Optional ByVal recordHistory As Boolean = True, Optional ByVal initialExpandDepth As Long = 1) As TraceTreeNode
    Dim tracker As Object: Set tracker = Infra_Error.Track("StartTrace")
    On Error GoTo ErrHandler

    If wb Is Nothing Or targetRange Is Nothing Then GoTo CleanExit

    Set m_Workbook = wb
    Dim isSilent As Boolean
    isSilent = True
    On Error Resume Next
    isSilent = (Not Application.Visible Or Test_Runner.IsRunning)
    On Error GoTo ErrHandler
    m_Index.EnsureIndexed wb, isSilent

    Set m_NodeLookup = CreateObject("Scripting.Dictionary")
    m_NodeLookup.CompareMode = vbTextCompare
    m_NextNodeSeq = 0

    Dim normDir As String
    normDir = NormalizeDirection(direction)

    Dim normAddr As String
    normAddr = Infra_FormulaParser.NormalizeAddress(targetRange.Address(False, False))
    Dim commaPos As Long
    commaPos = InStr(1, normAddr, ",", vbBinaryCompare)
    If commaPos > 0 Then normAddr = Left$(normAddr, commaPos - 1)

    Dim targetWs As Worksheet
    Set targetWs = targetRange.Worksheet

    Dim root As TraceTreeNode
    Set root = CreateNodeFromSheetAddress(wb, targetWs.Name, normAddr, vbNullString, normDir, 0, vbNullString)
    Set m_RootNode = root

    If recordHistory Then
        PushHistoryItem wb.Name, targetWs.Name, normAddr, normDir
    End If

    If normDir = "BOTH" Then
        BuildUnifiedDirectionGroups wb, root
    ElseIf root.HasChildren And initialExpandDepth >= 1 Then
        ExpandNodeToDepth wb, root, initialExpandDepth
    End If

    Set StartTrace = m_RootNode

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "StartTrace", Err
    Resume CleanExit
End Function

Public Function SwitchDirection(ByVal wb As Workbook, ByVal newDirection As String) As TraceTreeNode
    Dim tracker As Object: Set tracker = Infra_Error.Track("SwitchDirection")
    On Error GoTo ErrHandler

    If m_RootNode Is Nothing Or wb Is Nothing Then GoTo CleanExit
    Dim rng As Range
    Set rng = ResolveNodeRange(wb, m_RootNode)
    If rng Is Nothing Then GoTo CleanExit

    Set SwitchDirection = StartTrace(wb, rng, newDirection, False, 1)

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "SwitchDirection", Err
    Resume CleanExit
End Function

Public Function StepBack(ByVal wb As Workbook) As TraceTreeNode
    Dim tracker As Object: Set tracker = Infra_Error.Track("StepBack")
    On Error GoTo ErrHandler

    If Not Me.CanGoBack Or wb Is Nothing Then GoTo CleanExit
    m_HistoryPos = m_HistoryPos - 1
    Set StepBack = LoadHistoryAt(wb, m_HistoryPos)

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "StepBack", Err
    Resume CleanExit
End Function

Public Function StepForward(ByVal wb As Workbook) As TraceTreeNode
    Dim tracker As Object: Set tracker = Infra_Error.Track("StepForward")
    On Error GoTo ErrHandler

    If Not Me.CanGoForward Or wb Is Nothing Then GoTo CleanExit
    m_HistoryPos = m_HistoryPos + 1
    Set StepForward = LoadHistoryAt(wb, m_HistoryPos)

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "StepForward", Err
    Resume CleanExit
End Function

Public Function ReturnToInitialRoot(ByVal wb As Workbook) As TraceTreeNode
    Dim tracker As Object: Set tracker = Infra_Error.Track("ReturnToInitialRoot")
    On Error GoTo ErrHandler

    If m_History.Count = 0 Or wb Is Nothing Then GoTo CleanExit
    m_HistoryPos = 1
    Set ReturnToInitialRoot = LoadHistoryAt(wb, m_HistoryPos)

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "ReturnToInitialRoot", Err
    Resume CleanExit
End Function

Public Function GetNodeById(ByVal nodeId As String) As TraceTreeNode
    Dim tracker As Object: Set tracker = Infra_Error.Track("GetNodeById")
    On Error GoTo ErrHandler

    If Not m_NodeLookup Is Nothing Then
        If m_NodeLookup.Exists(nodeId) Then
            Set GetNodeById = m_NodeLookup(nodeId)
        End If
    End If

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "GetNodeById", Err
    Resume CleanExit
End Function

Public Sub ToggleNodeExpansion(ByVal wb As Workbook, ByVal nodeId As String)
    Dim tracker As Object: Set tracker = Infra_Error.Track("ToggleNodeExpansion")
    On Error GoTo ErrHandler

    Dim node As TraceTreeNode
    Set node = GetNodeById(nodeId)
    If node Is Nothing Then GoTo CleanExit
    If Not node.HasChildren Then GoTo CleanExit

    If node.IsExpanded Then
        node.IsExpanded = False
    Else
        ExpandNode wb, node
        node.IsExpanded = True
    End If

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "ToggleNodeExpansion", Err
    Resume CleanExit
End Sub

Public Sub ExpandNode(ByVal wb As Workbook, ByVal node As TraceTreeNode, Optional ByVal maxRangeCells As Long = 150)
    Dim tracker As Object: Set tracker = Infra_Error.Track("ExpandNode")
    On Error GoTo ErrHandler

    If wb Is Nothing Or node Is Nothing Then GoTo CleanExit
    If Not node.HasChildren Then GoTo CleanExit

    If Not node.ChildrenLoaded Then
        Dim ancestors As Object
        Set ancestors = BuildAncestorSet(node)

        If node.Direction = "PRECEDENT" Then
            LoadPrecedentChildren wb, node, ancestors, maxRangeCells
        Else
            LoadDependentChildren wb, node, ancestors
        End If
        node.ChildrenLoaded = True
        If node.Children.Count = 0 Then node.HasChildren = False
    End If

    node.IsExpanded = (node.Children.Count > 0)

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "ExpandNode", Err
    Resume CleanExit
End Sub

Public Sub ExpandAllToDepth(ByVal wb As Workbook, Optional ByVal maxDepth As Long = 3)
    Dim tracker As Object: Set tracker = Infra_Error.Track("ExpandAllToDepth")
    On Error GoTo ErrHandler

    If wb Is Nothing Or m_RootNode Is Nothing Then GoTo CleanExit
    ExpandNodeToDepth wb, m_RootNode, maxDepth

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "ExpandAllToDepth", Err
    Resume CleanExit
End Sub

Public Sub CollapseAllBelowRoot()
    Dim tracker As Object: Set tracker = Infra_Error.Track("CollapseAllBelowRoot")
    On Error GoTo ErrHandler

    If m_RootNode Is Nothing Then GoTo CleanExit
    Dim child As TraceTreeNode
    For Each child In m_RootNode.Children
        SetExpandedRecursive child, False
    Next child
    m_RootNode.IsExpanded = (m_RootNode.Children.Count > 0)

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "CollapseAllBelowRoot", Err
    Resume CleanExit
End Sub

Public Function GetVisibleRows(Optional ByVal filterMode As String = "ALL") As Collection
    Dim tracker As Object: Set tracker = Infra_Error.Track("GetVisibleRows")
    On Error GoTo ErrHandler

    Dim rowList As New Collection
    Set GetVisibleRows = rowList

    If m_RootNode Is Nothing Then GoTo CleanExit

    Dim normFilter As String
    normFilter = UCase$(Trim$(filterMode))
    If normFilter = vbNullString Then normFilter = "ALL"

    If m_RootNode.Direction = "BOTH" Then
        Dim grp As TraceTreeNode
        For Each grp In m_RootNode.Children
            AppendVisibleNodeRows grp, vbNullString, True, True, normFilter, rowList
        Next grp
    Else
        AppendVisibleNodeRows m_RootNode, vbNullString, True, True, normFilter, rowList
    End If

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "GetVisibleRows", Err
    Resume CleanExit
End Function

Public Function ResolveNodeRange(ByVal wb As Workbook, ByVal node As TraceTreeNode) As Range
    Dim tracker As Object: Set tracker = Infra_Error.Track("ResolveNodeRange")
    On Error GoTo ErrHandler

    If wb Is Nothing Or node Is Nothing Then GoTo CleanExit
    If node.SheetName = vbNullString Or node.AddressText = vbNullString Then GoTo CleanExit
    If node.NodeKind = "EXTERNAL" Or node.NodeKind = "INFO" Then GoTo CleanExit

    Dim ws As Worksheet
    Set ws = FindWorksheet(wb, node.SheetName)
    If ws Is Nothing Then GoTo CleanExit

    On Error Resume Next
    Set ResolveNodeRange = ws.Range(node.AddressText)
    Err.Clear
    On Error GoTo ErrHandler

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "ResolveNodeRange", Err
    Resume CleanExit
End Function

Public Function GetNodeBreadcrumbPath(ByVal node As TraceTreeNode) As String
    Dim tracker As Object: Set tracker = Infra_Error.Track("GetNodeBreadcrumbPath")
    On Error GoTo ErrHandler

    If node Is Nothing Then GoTo CleanExit

    Dim parts As New Collection
    Dim cur As TraceTreeNode
    Set cur = node
    Dim safety As Long

    Do While Not cur Is Nothing And safety < 100
        Dim labelPart As String
        If cur.NodeKind = "GROUP" Then
            labelPart = cur.ContextLabel
        ElseIf cur.ContextLabel <> vbNullString Then
            labelPart = cur.ContextLabel & " (" & cur.LocationText & ")"
        Else
            labelPart = cur.LocationText
        End If
        parts.Add labelPart
        If cur.ParentNodeId = vbNullString Then Exit Do
        Set cur = GetNodeById(cur.ParentNodeId)
        safety = safety + 1
    Loop

    Dim res As String
    Dim idx As Long
    For idx = parts.Count To 1 Step -1
        If res <> vbNullString Then res = res & "  >  "
        res = res & CStr(parts(idx))
    Next idx

    GetNodeBreadcrumbPath = res

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "GetNodeBreadcrumbPath", Err
    Resume CleanExit
End Function

Public Sub ApplyTemporaryHighlight(ByVal targetRange As Range)
    Dim tracker As Object: Set tracker = Infra_Error.Track("ApplyTemporaryHighlight")
    On Error GoTo ErrHandler

    ClearTemporaryHighlight
    If targetRange Is Nothing Then GoTo CleanExit

    ' Avoid modifying tens of thousands of cells on full-column references
    Dim effectiveRange As Range
    If targetRange.Cells.CountLarge > 2500 Then
        Dim ws As Worksheet
        Set ws = targetRange.Worksheet
        On Error Resume Next
        Set effectiveRange = Application.Intersect(targetRange, ws.UsedRange)
        On Error GoTo ErrHandler
        If effectiveRange Is Nothing Then GoTo CleanExit
        If effectiveRange.Cells.CountLarge > 2500 Then GoTo CleanExit
    Else
        Set effectiveRange = targetRange
    End If

    Set m_HighlightSnapshots = New Collection
    Set m_HighlightedRange = effectiveRange

    Dim cell As Range
    For Each cell In effectiveRange.Cells
        Dim snap As Variant
        Dim clrIdx As Variant
        Dim clrVal As Variant
        Dim patVal As Variant
        Dim tintVal As Variant
        On Error Resume Next
        clrIdx = cell.Interior.ColorIndex
        clrVal = cell.Interior.Color
        patVal = cell.Interior.Pattern
        tintVal = cell.Interior.TintAndShade
        Err.Clear
        On Error GoTo ErrHandler
        snap = Array(cell, clrIdx, clrVal, patVal, tintVal)
        m_HighlightSnapshots.Add snap
        cell.Interior.Color = RGB(255, 242, 188)
    Next cell

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "ApplyTemporaryHighlight", Err
    Resume CleanExit
End Sub

Public Sub ClearTemporaryHighlight()
    Dim tracker As Object: Set tracker = Infra_Error.Track("ClearTemporaryHighlight")
    On Error GoTo ErrHandler

    If m_HighlightSnapshots Is Nothing Then GoTo CleanExit
    If m_HighlightSnapshots.Count = 0 Then GoTo CleanExit

    Dim idx As Long
    For idx = m_HighlightSnapshots.Count To 1 Step -1
        Dim snap As Variant
        snap = m_HighlightSnapshots(idx)
        Dim cell As Range
        Set cell = snap(0)
        On Error Resume Next
        If VarType(snap(1)) = vbLong Or VarType(snap(1)) = vbInteger Then
            If CLng(snap(1)) = xlColorIndexNone Then
                cell.Interior.ColorIndex = xlColorIndexNone
            Else
                cell.Interior.Pattern = snap(3)
                cell.Interior.Color = snap(2)
                If Not IsNull(snap(4)) Then cell.Interior.TintAndShade = snap(4)
            End If
        Else
            cell.Interior.ColorIndex = xlColorIndexNone
        End If
        Err.Clear
        On Error GoTo ErrHandler
    Next idx

    Set m_HighlightSnapshots = New Collection
    Set m_HighlightedRange = Nothing

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "ClearTemporaryHighlight", Err
    Resume CleanExit
End Sub

Public Function DetectContextLabel(ByVal ws As Worksheet, ByVal targetRow As Long, ByVal targetCol As Long) As String
    Dim tracker As Object: Set tracker = Infra_Error.Track("DetectContextLabel")
    On Error GoTo ErrHandler

    If ws Is Nothing Or targetRow < 1 Or targetCol < 1 Then GoTo CleanExit

    Dim rowLabel As String
    Dim colLabel As String

    ' 1. Scan left for row header (prefer text label)
    Dim minCol As Long
    minCol = targetCol - 15
    If minCol < 1 Then minCol = 1
    Dim c As Long
    For c = targetCol - 1 To minCol Step -1
        Dim lv As Variant
        lv = SafeCellValue(ws.Cells(targetRow, c))
        If IsDescriptiveLabel(lv) Then
            rowLabel = CleanLabelText(CStr(lv))
            Exit For
        End If
    Next c

    ' 2. Scan up for column header (text or integer year like 2026)
    Dim minRow As Long
    minRow = targetRow - 20
    If minRow < 1 Then minRow = 1
    Dim r As Long
    For r = targetRow - 1 To minRow Step -1
        Dim uv As Variant
        uv = SafeCellValue(ws.Cells(r, targetCol))
        If IsColumnHeaderCandidate(uv) Then
            colLabel = CleanLabelText(CStr(uv))
            Exit For
        End If
    Next r

    If rowLabel <> vbNullString And colLabel <> vbNullString Then
        DetectContextLabel = rowLabel & " | " & colLabel
    ElseIf rowLabel <> vbNullString Then
        DetectContextLabel = rowLabel
    Else
        DetectContextLabel = colLabel
    End If

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "DetectContextLabel", Err
    Resume CleanExit
End Function

' --- Private Tree & Node Helpers ---

Private Function CreateNodeFromSheetAddress(ByVal wb As Workbook, ByVal sheetName As String, ByVal addrText As String, ByVal parentId As String, ByVal direction As String, ByVal depth As Long, ByVal namedRangeName As String) As TraceTreeNode
    Dim node As New TraceTreeNode
    m_NextNodeSeq = m_NextNodeSeq + 1
    node.NodeId = "N" & CStr(m_NextNodeSeq)
    node.ParentNodeId = parentId
    node.Direction = direction
    node.Depth = depth
    If Not wb Is Nothing Then node.WorkbookName = wb.Name
    node.SheetName = sheetName
    node.AddressText = Infra_FormulaParser.NormalizeAddress(addrText)
    node.NamedRangeName = namedRangeName

    Dim r1 As Long, c1 As Long, r2 As Long, c2 As Long
    If Infra_FormulaParser.TryParseA1Bounds(node.AddressText, r1, c1, r2, c2) Then
        node.StartRow = r1
        node.StartCol = c1
        node.EndRow = r2
        node.EndCol = c2
        If r1 = r2 And c1 = c2 Then
            node.AddressText = Infra_FormulaParser.FormatCellA1(r1, c1)
        End If
    End If
    node.BranchKey = UCase$(node.SheetName & "!" & node.AddressText)

    Dim ws As Worksheet
    Set ws = FindWorksheet(wb, node.SheetName)
    If ws Is Nothing Then
        node.NodeKind = "MISSING"
        node.DisplayValue = "[Missing Sheet]"
        m_NodeLookup.Add node.NodeId, node
        Set CreateNodeFromSheetAddress = node
        Exit Function
    End If

    If node.StartRow = node.EndRow And node.StartCol = node.EndCol And node.StartRow > 0 Then
        Dim cell As Range
        Set cell = ws.Cells(node.StartRow, node.StartCol)
        node.ContextLabel = DetectContextLabel(ws, node.StartRow, node.StartCol)
        If node.ContextLabel = vbNullString And node.NamedRangeName <> vbNullString Then
            node.ContextLabel = node.NamedRangeName
        End If

        Dim cachedEntry As Variant
        cachedEntry = m_Index.GetFormulaEntry(ws.Name, node.StartRow, node.StartCol)
        If Not IsEmpty(cachedEntry) Then
            node.FormulaText = CStr(cachedEntry(4))
        Else
            Dim rawF2 As Variant
            rawF2 = cell.Formula2
            If VarType(rawF2) = vbString And Left$(CStr(rawF2), 1) = "=" Then
                node.FormulaText = CStr(rawF2)
            End If
        End If

        node.DisplayValue = FormatCellDisplayValue(cell)

        Dim vVal As Variant
        vVal = SafeCellValue(cell)
        If IsError(vVal) Then
            node.NodeKind = "ERROR"
        ElseIf node.FormulaText <> vbNullString Then
            node.NodeKind = "FORMULA"
            If Infra_FormulaParser.ContainsVolatileDynamicFunction(node.FormulaText) Then
                node.NoteText = "Dynamic INDIRECT/OFFSET"
            End If
        ElseIf IsEmpty(vVal) Or (VarType(vVal) = vbString And CStr(vVal) = vbNullString) Then
            node.NodeKind = "EMPTY"
            node.DisplayValue = "(blank)"
        Else
            node.NodeKind = "INPUT"
        End If

        If direction = "PRECEDENT" Then
            If node.NodeKind = "FORMULA" Or (node.NodeKind = "ERROR" And node.FormulaText <> vbNullString) Then
                Dim directRefs As Collection
                Set directRefs = m_Index.GetDirectPrecedentRefsForCell(wb, ws.Name, node.StartRow, node.StartCol, node.FormulaText)
                node.HasChildren = (directRefs.Count > 0)
            End If
        ElseIf direction = "BOTH" Then
            node.HasChildren = True
        Else
            node.HasChildren = m_Index.HasDirectDependent(ws.Name, node.StartRow, node.StartCol, node.EndRow, node.EndCol)
        End If
    Else
        ' Multi-cell range
        node.NodeKind = "RANGE"
        node.ContextLabel = DetectRangeContextLabel(ws, node.StartRow, node.StartCol, node.NamedRangeName)
        Dim cellCount As Double
        cellCount = CDbl(node.EndRow - node.StartRow + 1) * CDbl(node.EndCol - node.StartCol + 1)
        node.DisplayValue = "[Range: " & Format$(cellCount, "#,##0") & " cells]"
        If direction = "PRECEDENT" Or direction = "BOTH" Then
            node.HasChildren = True
        Else
            node.HasChildren = m_Index.HasDirectDependent(ws.Name, node.StartRow, node.StartCol, node.EndRow, node.EndCol)
        End If
    End If

    m_NodeLookup.Add node.NodeId, node
    Set CreateNodeFromSheetAddress = node
End Function

Private Sub LoadPrecedentChildren(ByVal wb As Workbook, ByVal node As TraceTreeNode, ByVal ancestors As Object, ByVal maxRangeCells As Long)
    Dim ws As Worksheet
    Set ws = FindWorksheet(wb, node.SheetName)
    If ws Is Nothing Then Exit Sub

    If node.NodeKind = "RANGE" Then
        LoadRangeInnerCells wb, ws, node, ancestors, maxRangeCells
        Exit Sub
    End If

    Dim refs As Collection
    Set refs = m_Index.GetDirectPrecedentRefsForCell(wb, node.SheetName, node.StartRow, node.StartCol, node.FormulaText)
    If refs Is Nothing Then Exit Sub

    Dim refObj As TraceReference
    For Each refObj In refs
        If refObj.IsExternal Then
            m_NextNodeSeq = m_NextNodeSeq + 1
            Dim extNode As New TraceTreeNode
            extNode.NodeId = "N" & CStr(m_NextNodeSeq)
            extNode.ParentNodeId = node.NodeId
            extNode.Direction = node.Direction
            extNode.Depth = node.Depth + 1
            extNode.WorkbookName = refObj.ExternalBook
            extNode.SheetName = refObj.SheetName
            extNode.AddressText = "[" & refObj.ExternalBook & "]" & refObj.SheetName & "!" & refObj.AddressText
            extNode.ContextLabel = IIf(refObj.NamedRangeName <> vbNullString, refObj.NamedRangeName, "External Workbook Link")
            extNode.DisplayValue = "[External]"
            extNode.NodeKind = "EXTERNAL"
            extNode.HasChildren = False
            m_NodeLookup.Add extNode.NodeId, extNode
            node.Children.Add extNode
        Else
            Dim sheetNames As Collection
            If refObj.EndSheetName <> vbNullString Then
                Set sheetNames = Infra_FormulaParser.Expand3DSheetNames(wb, refObj.SheetName, refObj.EndSheetName)
            Else
                Set sheetNames = New Collection
                sheetNames.Add IIf(refObj.SheetName <> vbNullString, refObj.SheetName, node.SheetName)
            End If

            Dim sh As Variant
            For Each sh In sheetNames
                Dim childKey As String
                childKey = UCase$(CStr(sh) & "!" & refObj.AddressText)
                Dim childNode As TraceTreeNode
                Set childNode = CreateNodeFromSheetAddress(wb, CStr(sh), refObj.AddressText, node.NodeId, node.Direction, node.Depth + 1, refObj.NamedRangeName)
                If ancestors.Exists(childNode.BranchKey) Then
                    childNode.NodeKind = "CIRCULAR"
                    childNode.NoteText = "Circular Reference"
                    childNode.HasChildren = False
                End If
                node.Children.Add childNode
            Next sh
        End If
    Next refObj
End Sub

Private Sub LoadRangeInnerCells(ByVal wb As Workbook, ByVal ws As Worksheet, ByVal rangeNode As TraceTreeNode, ByVal ancestors As Object, ByVal maxRangeCells As Long)
    Dim rng As Range
    On Error Resume Next
    Set rng = Application.Intersect(ws.Range(rangeNode.AddressText), ws.UsedRange)
    On Error GoTo 0
    If rng Is Nothing Then Exit Sub

    Dim addedCount As Long
    Dim area As Range
    For Each area In rng.Areas
        Dim baseR As Long, baseC As Long
        baseR = area.Row
        baseC = area.Column

        If area.Cells.CountLarge = 1 Then
            Dim sv As Variant
            Dim sf As Variant
            sv = area.Value
            sf = area.Formula2
            If Not IsEmpty(sv) Or (VarType(sf) = vbString And Left$(CStr(sf), 1) = "=") Then
                If addedCount < maxRangeCells Then
                    AddInnerRangeCellChild wb, ws.Name, baseR, baseC, rangeNode, ancestors
                    addedCount = addedCount + 1
                End If
            End If
        Else
            Dim vals As Variant
            Dim frms As Variant
            vals = area.Value
            frms = area.Formula2
            If IsArray(vals) Then
                Dim r As Long, c As Long
                For r = LBound(vals, 1) To UBound(vals, 1)
                    For c = LBound(vals, 2) To UBound(vals, 2)
                        Dim vItem As Variant
                        Dim fItem As Variant
                        vItem = vals(r, c)
                        fItem = frms(r, c)
                        Dim hasContent As Boolean
                        hasContent = Not IsEmpty(vItem)
                        If Not hasContent And VarType(fItem) = vbString Then
                            hasContent = (Left$(CStr(fItem), 1) = "=")
                        End If
                        If hasContent Then
                            If addedCount < maxRangeCells Then
                                AddInnerRangeCellChild wb, ws.Name, baseR + r - 1, baseC + c - 1, rangeNode, ancestors
                                addedCount = addedCount + 1
                            Else
                                m_NextNodeSeq = m_NextNodeSeq + 1
                                Dim infoNode As New TraceTreeNode
                                infoNode.NodeId = "N" & CStr(m_NextNodeSeq)
                                infoNode.ParentNodeId = rangeNode.NodeId
                                infoNode.Direction = rangeNode.Direction
                                infoNode.Depth = rangeNode.Depth + 1
                                infoNode.SheetName = ws.Name
                                infoNode.AddressText = rangeNode.AddressText
                                infoNode.ContextLabel = "... (showing first " & CStr(maxRangeCells) & " non-empty cells)"
                                infoNode.DisplayValue = "[Truncated]"
                                infoNode.NodeKind = "INFO"
                                infoNode.HasChildren = False
                                m_NodeLookup.Add infoNode.NodeId, infoNode
                                rangeNode.Children.Add infoNode
                                Exit Sub
                            End If
                        End If
                    Next c
                Next r
            End If
        End If
    Next area
End Sub

Private Sub AddInnerRangeCellChild(ByVal wb As Workbook, ByVal sheetName As String, ByVal r As Long, ByVal c As Long, ByVal parentNode As TraceTreeNode, ByVal ancestors As Object)
    Dim addr As String
    addr = Infra_FormulaParser.FormatCellA1(r, c)
    Dim child As TraceTreeNode
    Set child = CreateNodeFromSheetAddress(wb, sheetName, addr, parentNode.NodeId, parentNode.Direction, parentNode.Depth + 1, vbNullString)
    If ancestors.Exists(child.BranchKey) Then
        child.NodeKind = "CIRCULAR"
        child.NoteText = "Circular Reference"
        child.HasChildren = False
    End If
    parentNode.Children.Add child
End Sub

Private Sub LoadDependentChildren(ByVal wb As Workbook, ByVal node As TraceTreeNode, ByVal ancestors As Object)
    If node.StartRow < 1 Or node.StartCol < 1 Then Exit Sub

    Const MAX_DEPENDENT_CHILDREN As Long = 200
    Const DEPENDENT_QUERY_BUDGET_SEC As Double = 4#

    Dim deps As Collection
    Set deps = m_Index.GetDirectDependentEntries(node.SheetName, node.StartRow, node.StartCol, node.EndRow, node.EndCol, MAX_DEPENDENT_CHILDREN + 1, DEPENDENT_QUERY_BUDGET_SEC)
    If deps Is Nothing Then Exit Sub

    Dim batchStart As Double
    batchStart = Timer

    Dim entry As Variant
    Dim addedCount As Long
    Dim checkBudget As Double
    For Each entry In deps
        addedCount = addedCount + 1
        If addedCount > MAX_DEPENDENT_CHILDREN Then
            Dim moreNode As New TraceTreeNode
            m_NextNodeSeq = m_NextNodeSeq + 1
            moreNode.NodeId = "N" & CStr(m_NextNodeSeq)
            moreNode.ParentNodeId = node.NodeId
            moreNode.Direction = node.Direction
            moreNode.Depth = node.Depth + 1
            moreNode.WorkbookName = node.WorkbookName
            moreNode.SheetName = node.SheetName
            moreNode.NodeKind = "INFO"
            moreNode.ContextLabel = "More dependents exist..."
            moreNode.DisplayValue = "(showing first " & CStr(MAX_DEPENDENT_CHILDREN) & ")"
            moreNode.HasChildren = False
            m_NodeLookup.Add moreNode.NodeId, moreNode
            node.Children.Add moreNode
            Exit For
        End If

        If addedCount Mod 25 = 0 Then
            If Application.Visible Then Infra_Progress.YieldIfDue addedCount
        End If

        ' Avoid O(N^2) child expansion checks when a cell feeds hundreds of formulas
        checkBudget = 0.2
        If Infra_Diagnostics.TimerElapsedSeconds(batchStart) > 1.5 Then checkBudget = 0.02

        Dim depSheet As String
        Dim depAddr As String
        depSheet = CStr(entry(0))
        depAddr = CStr(entry(3))
        Dim child As TraceTreeNode
        If checkBudget <= 0.02 Then
            Set child = CreateNodeFromSheetAddress(wb, depSheet, depAddr, node.NodeId, "PRECEDENT", node.Depth + 1, vbNullString)
            child.Direction = node.Direction
            child.HasChildren = False
        Else
            Set child = CreateNodeFromSheetAddress(wb, depSheet, depAddr, node.NodeId, node.Direction, node.Depth + 1, vbNullString)
        End If
        If ancestors.Exists(child.BranchKey) Then
            child.NodeKind = "CIRCULAR"
            child.NoteText = "Circular Reference"
            child.HasChildren = False
        End If
        node.Children.Add child
    Next entry
End Sub

Private Sub ExpandNodeToDepth(ByVal wb As Workbook, ByVal node As TraceTreeNode, ByVal remainingDepth As Long)
    If remainingDepth <= 0 Or node Is Nothing Then Exit Sub
    If Not node.HasChildren Or node.NodeKind = "CIRCULAR" Then Exit Sub

    ExpandNode wb, node
    If remainingDepth > 1 Then
        Dim child As TraceTreeNode
        For Each child In node.Children
            ' Auto-expand formulas cleanly; leave large RANGE groups collapsed until clicked unless depth > 1 requested
            If child.NodeKind <> "RANGE" And child.HasChildren Then
                ExpandNodeToDepth wb, child, remainingDepth - 1
            End If
        Next child
    End If
End Sub

Private Sub SetExpandedRecursive(ByVal node As TraceTreeNode, ByVal expanded As Boolean)
    node.IsExpanded = expanded
    Dim child As TraceTreeNode
    For Each child In node.Children
        SetExpandedRecursive child, expanded
    Next child
End Sub

Private Sub AppendVisibleNodeRows(ByVal node As TraceTreeNode, ByVal indentPrefix As String, ByVal isRoot As Boolean, ByVal isLast As Boolean, ByVal filterMode As String, ByVal rowList As Collection)
    If Not NodeOrDescendantMatchesFilter(node, filterMode) Then Exit Sub

    Dim glyph As String
    If node.HasChildren Then
        glyph = IIf(node.IsExpanded, ChrW$(9660) & " ", ChrW$(9654) & " ")
    Else
        glyph = ChrW$(8226) & " "
    End If

    Dim connector As String
    Dim nextPrefix As String
    If isRoot Then
        connector = vbNullString
        nextPrefix = vbNullString
    ElseIf isLast Then
        connector = ChrW$(9492) & ChrW$(9472) & " "
        nextPrefix = indentPrefix & "   "
    Else
        connector = ChrW$(9500) & ChrW$(9472) & " "
        nextPrefix = indentPrefix & ChrW$(9474) & "  "
    End If

    Dim labelText As String
    If node.ContextLabel <> vbNullString Then
        labelText = node.ContextLabel
    ElseIf node.NamedRangeName <> vbNullString Then
        labelText = node.NamedRangeName
    Else
        labelText = node.LocationText
    End If

    Dim col1 As String
    col1 = indentPrefix & connector & glyph & labelText

    Dim col2 As String
    col2 = node.LocationText

    Dim col3 As String
    col3 = node.DisplayValue

    Dim col4 As String
    col4 = FormatTypeBadge(node)

    rowList.Add Array(node, col1, col2, col3, col4)

    If node.IsExpanded And node.Children.Count > 0 Then
        Dim visibleKids As New Collection
        Dim kid As TraceTreeNode
        For Each kid In node.Children
            If NodeOrDescendantMatchesFilter(kid, filterMode) Then
                visibleKids.Add kid
            End If
        Next kid

        Dim idx As Long
        For idx = 1 To visibleKids.Count
            AppendVisibleNodeRows visibleKids(idx), nextPrefix, False, (idx = visibleKids.Count), filterMode, rowList
        Next idx
    End If
End Sub

Private Function NodeOrDescendantMatchesFilter(ByVal node As TraceTreeNode, ByVal filterMode As String) As Boolean
    If filterMode = "ALL" Then
        NodeOrDescendantMatchesFilter = True
        Exit Function
    End If

    If filterMode = "INPUTS" Then
        If node.NodeKind = "INPUT" Or node.NodeKind = "EXTERNAL" Or node.NodeKind = "EMPTY" Then
            NodeOrDescendantMatchesFilter = True
            Exit Function
        End If
    ElseIf filterMode = "ERRORS" Then
        If node.NodeKind = "ERROR" Or node.NodeKind = "EXTERNAL" Or node.NodeKind = "MISSING" Or node.NodeKind = "CIRCULAR" Or node.NoteText <> vbNullString Then
            NodeOrDescendantMatchesFilter = True
            Exit Function
        End If
    End If

    ' Keep branch ancestor visible if any loaded descendant matches
    If node.Children.Count > 0 Then
        Dim child As TraceTreeNode
        For Each child In node.Children
            If NodeOrDescendantMatchesFilter(child, filterMode) Then
                NodeOrDescendantMatchesFilter = True
                Exit Function
            End If
        Next child
    End If
End Function

Private Function FormatTypeBadge(ByVal node As TraceTreeNode) As String
    Dim badge As String
    Select Case node.NodeKind
        Case "INPUT": badge = "[Input]"
        Case "FORMULA": badge = "[Formula]"
        Case "RANGE": badge = "[Range]"
        Case "EXTERNAL": badge = "[External]"
        Case "ERROR": badge = "[Error]"
        Case "CIRCULAR": badge = "[Circular Ref]"
        Case "EMPTY": badge = "[Blank]"
        Case "MISSING": badge = "[Missing]"
        Case "INFO": badge = "[Info]"
        Case "GROUP": badge = vbNullString
        Case Else: badge = "[" & node.NodeKind & "]"
    End Select
    If node.NoteText <> vbNullString And node.NodeKind <> "CIRCULAR" Then
        badge = badge & " (" & node.NoteText & ")"
    End If
    FormatTypeBadge = badge
End Function

Private Function BuildAncestorSet(ByVal node As TraceTreeNode) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    Dim cur As TraceTreeNode
    Set cur = node
    Dim safety As Long
    Do While Not cur Is Nothing And safety < 100
        If cur.BranchKey <> vbNullString Then
            If Not dict.Exists(cur.BranchKey) Then dict.Add cur.BranchKey, True
        End If
        If cur.ParentNodeId = vbNullString Then Exit Do
        Set cur = GetNodeById(cur.ParentNodeId)
        safety = safety + 1
    Loop

    Set BuildAncestorSet = dict
End Function

Private Sub PushHistoryItem(ByVal wbName As String, ByVal sheetName As String, ByVal addrText As String, ByVal direction As String)
    ' Truncate any forward entries if branching after Back
    Dim idx As Long
    For idx = m_History.Count To m_HistoryPos + 1 Step -1
        m_History.Remove idx
    Next idx

    If m_History.Count > 0 Then
        Dim topItem As Variant
        topItem = m_History(m_History.Count)
        If StrComp(CStr(topItem(1)), sheetName, vbTextCompare) = 0 And _
           StrComp(CStr(topItem(2)), addrText, vbTextCompare) = 0 And _
           StrComp(CStr(topItem(3)), direction, vbTextCompare) = 0 Then
            m_HistoryPos = m_History.Count
            Exit Sub
        End If
    End If

    m_History.Add Array(wbName, sheetName, addrText, direction)
    m_HistoryPos = m_History.Count
End Sub

Private Function LoadHistoryAt(ByVal wb As Workbook, ByVal histPos As Long) As TraceTreeNode
    If histPos < 1 Or histPos > m_History.Count Then Exit Function
    Dim item As Variant
    item = m_History(histPos)

    Dim ws As Worksheet
    Set ws = FindWorksheet(wb, CStr(item(1)))
    If ws Is Nothing Then Exit Function

    Dim rng As Range
    On Error Resume Next
    Set rng = ws.Range(CStr(item(2)))
    On Error GoTo 0
    If rng Is Nothing Then Exit Function

    Set LoadHistoryAt = StartTrace(wb, rng, CStr(item(3)), False, 1)
End Function

Private Sub BuildUnifiedDirectionGroups(ByVal wb As Workbook, ByVal root As TraceTreeNode)
    Dim ancestors As Object
    Set ancestors = BuildAncestorSet(root)

    ' 1. SOURCES (Upstream Precedents)
    Dim grpSrc As New TraceTreeNode
    m_NextNodeSeq = m_NextNodeSeq + 1
    grpSrc.NodeId = "N" & CStr(m_NextNodeSeq)
    grpSrc.ParentNodeId = root.NodeId
    grpSrc.Direction = "PRECEDENT"
    grpSrc.Depth = 1
    grpSrc.WorkbookName = root.WorkbookName
    grpSrc.SheetName = root.SheetName
    grpSrc.AddressText = root.AddressText
    grpSrc.StartRow = root.StartRow
    grpSrc.StartCol = root.StartCol
    grpSrc.EndRow = root.EndRow
    grpSrc.EndCol = root.EndCol
    grpSrc.FormulaText = root.FormulaText
    grpSrc.NodeKind = "GROUP"
    grpSrc.ChildrenLoaded = True
    m_NodeLookup.Add grpSrc.NodeId, grpSrc

    If root.NodeKind = "FORMULA" Or root.NodeKind = "RANGE" Or (root.NodeKind = "ERROR" And root.FormulaText <> vbNullString) Then
        LoadPrecedentChildren wb, grpSrc, ancestors, 150
    End If
    grpSrc.ContextLabel = "SOURCES (" & CStr(grpSrc.Children.Count) & ")"
    If grpSrc.Children.Count = 0 Then
        grpSrc.DisplayValue = IIf(root.NodeKind = "INPUT", "Input", "None")
    Else
        grpSrc.DisplayValue = vbNullString
    End If
    grpSrc.HasChildren = (grpSrc.Children.Count > 0)
    grpSrc.IsExpanded = grpSrc.HasChildren
    root.Children.Add grpSrc

    ' 2. USED BY (Downstream Dependents)
    Dim grpDep As New TraceTreeNode
    m_NextNodeSeq = m_NextNodeSeq + 1
    grpDep.NodeId = "N" & CStr(m_NextNodeSeq)
    grpDep.ParentNodeId = root.NodeId
    grpDep.Direction = "DEPENDENT"
    grpDep.Depth = 1
    grpDep.WorkbookName = root.WorkbookName
    grpDep.SheetName = root.SheetName
    grpDep.AddressText = root.AddressText
    grpDep.StartRow = root.StartRow
    grpDep.StartCol = root.StartCol
    grpDep.EndRow = root.EndRow
    grpDep.EndCol = root.EndCol
    grpDep.FormulaText = root.FormulaText
    grpDep.NodeKind = "GROUP"
    grpDep.ChildrenLoaded = True
    m_NodeLookup.Add grpDep.NodeId, grpDep

    LoadDependentChildren wb, grpDep, ancestors
    grpDep.ContextLabel = "USED BY (" & CStr(grpDep.Children.Count) & ")"
    If grpDep.Children.Count = 0 Then
        grpDep.DisplayValue = "None"
    Else
        grpDep.DisplayValue = vbNullString
    End If
    grpDep.HasChildren = (grpDep.Children.Count > 0)
    grpDep.IsExpanded = grpDep.HasChildren
    root.Children.Add grpDep

    root.HasChildren = True
    root.ChildrenLoaded = True
    root.IsExpanded = True
End Sub

Private Function NormalizeDirection(ByVal direction As String) As String
    Dim uDir As String
    uDir = UCase$(Trim$(direction))
    If uDir = "BOTH" Or uDir = "UNIFIED" Then
        NormalizeDirection = "BOTH"
    ElseIf InStr(1, uDir, "DEP", vbBinaryCompare) > 0 Then
        NormalizeDirection = "DEPENDENT"
    Else
        NormalizeDirection = "PRECEDENT"
    End If
End Function

Private Function FindWorksheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    If wb Is Nothing Or sheetName = vbNullString Then Exit Function
    On Error Resume Next
    Set FindWorksheet = wb.Worksheets(sheetName)
    On Error GoTo 0
End Function

Private Function DetectRangeContextLabel(ByVal ws As Worksheet, ByVal r1 As Long, ByVal c1 As Long, ByVal namedRangeName As String) As String
    If namedRangeName <> vbNullString Then
        DetectRangeContextLabel = namedRangeName
    ElseIf r1 > 0 And c1 > 0 Then
        Dim lbl As String
        lbl = DetectContextLabel(ws, r1, c1)
        DetectRangeContextLabel = lbl
    End If
End Function

Private Function SafeCellValue(ByVal cell As Range) As Variant
    On Error Resume Next
    SafeCellValue = cell.Value
    If Err.Number <> 0 Then
        SafeCellValue = CVErr(xlErrValue)
        Err.Clear
    End If
    On Error GoTo 0
End Function

Private Function FormatCellDisplayValue(ByVal cell As Range) As String
    Dim v As Variant
    v = SafeCellValue(cell)
    If IsError(v) Then
        FormatCellDisplayValue = SafeErrorText(cell)
        Exit Function
    End If
    If IsEmpty(v) Then
        FormatCellDisplayValue = "(blank)"
        Exit Function
    End If

    Dim txt As String
    On Error Resume Next
    txt = Trim$(CStr(cell.Text))
    Err.Clear
    On Error GoTo 0

    If txt = vbNullString Or InStr(1, txt, "###", vbBinaryCompare) > 0 Then
        txt = CStr(v)
    End If
    If Len(txt) > 36 Then txt = Left$(txt, 33) & "..."
    FormatCellDisplayValue = txt
End Function

Private Function SafeErrorText(ByVal cell As Range) As String
    On Error Resume Next
    SafeErrorText = Trim$(CStr(cell.Text))
    If SafeErrorText = vbNullString Then SafeErrorText = "#ERROR!"
    Err.Clear
    On Error GoTo 0
End Function

Private Function IsDescriptiveLabel(ByVal v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) <> vbString Then Exit Function
    Dim s As String
    s = Trim$(CStr(v))
    If s = vbNullString Then Exit Function
    If Len(s) = 1 And InStr(1, "-_=|:/*", s, vbBinaryCompare) > 0 Then Exit Function
    If IsNumeric(s) Then Exit Function
    IsDescriptiveLabel = True
End Function

Private Function IsColumnHeaderCandidate(ByVal v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbString Then
        Dim s As String
        s = Trim$(CStr(v))
        If s = vbNullString Then Exit Function
        If Len(s) = 1 And InStr(1, "-_=|:/*", s, vbBinaryCompare) > 0 Then Exit Function
        IsColumnHeaderCandidate = True
    ElseIf IsDate(v) Then
        IsColumnHeaderCandidate = True
    ElseIf IsNumeric(v) Then
        ' Capture fiscal year integers like 2024..2040 cleanly
        Dim dVal As Double
        dVal = CDbl(v)
        If dVal = Int(dVal) And dVal >= 1900 And dVal <= 2100 Then
            IsColumnHeaderCandidate = True
        End If
    End If
End Function

Private Function CleanLabelText(ByVal s As String) As String
    Dim res As String
    res = Trim$(Replace(Replace(s, vbCr, " "), vbLf, " "))
    Do While InStr(1, res, "  ", vbBinaryCompare) > 0
        res = Replace(res, "  ", " ")
    Loop
    If Len(res) > 36 Then res = Left$(res, 33) & "..."
    CleanLabelText = res
End Function
