VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UI_ModelExplorer 
   Caption         =   "Beaver Model Explorer"
   ClientHeight    =   5480
   ClientLeft      =   100
   ClientTop       =   420
   ClientWidth     =   6800
   OleObjectBlob   =   "UI_ModelExplorer.frx":0000
   StartUpPosition =   0  'Manual
End
Attribute VB_Name = "UI_ModelExplorer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' @Module: UI_ModelExplorer
' @Category: UI
' @Description: Floating modeless dependency tree navigator for tracing financial model precedents and dependents across sheets.
' @ManagedBy: BeaverAddin Agent
' @Dependencies: ActionContext, TraceTreeNode, Infra_FormulaTracer, Infra_FormulaParser, Infra_Error

Private m_Tracer As Infra_FormulaTracer
Private m_Workbook As Workbook
Private m_Direction As String
Private m_FilterMode As String
Private m_HighlightEnabled As Boolean
Private m_VisibleNodes As Collection
Private m_SuppressEvents As Boolean
Private m_IgnoreKeyClick As Boolean

Private WithEvents m_CmbFilter As MSForms.ComboBox

Private m_LblRootSummary As Object
Private m_LblIndexInfo As Object
Private m_LblLocationType As Object
Private m_LblBreadcrumb As Object
Private m_TxtFormula As Object
Private m_LblStatus As Object

Public Property Get CurrentDirection() As String
    CurrentDirection = m_Direction
End Property

Public Property Get VisibleRowCount() As Long
    If m_VisibleNodes Is Nothing Then
        VisibleRowCount = 0
    Else
        VisibleRowCount = m_VisibleNodes.Count
    End If
End Property

Public Property Get CurrentRootLocation() As String
    If Not m_Tracer Is Nothing Then
        If Not m_Tracer.CurrentRoot Is Nothing Then
            CurrentRootLocation = m_Tracer.CurrentRoot.LocationText
        End If
    End If
End Property

Public Property Get SelectedLocation() As String
    Dim node As TraceTreeNode
    Set node = GetSelectedNode()
    If Not node Is Nothing Then
        SelectedLocation = node.LocationText
    End If
End Property

Public Property Get Tracer() As Infra_FormulaTracer
    Set Tracer = m_Tracer
End Property

Public Sub ConfigureExplorer(ByVal wb As Workbook, ByVal targetRange As Range, Optional ByVal initialDirection As String = "BOTH")
    Dim tracker As Object: Set tracker = Infra_Error.Track("ConfigureExplorer")
    Dim prevCursor As Variant
    On Error GoTo ErrHandler

    If Application.Visible Then
        On Error Resume Next
        prevCursor = Application.Cursor
        Application.Cursor = xlWait
        On Error GoTo ErrHandler
    End If

    If m_Tracer Is Nothing Then Set m_Tracer = New Infra_FormulaTracer
    Set m_Workbook = wb

    Dim uDir As String
    uDir = UCase$(Trim$(initialDirection))
    If uDir = "BOTH" Or uDir = "UNIFIED" Or uDir = vbNullString Then
        m_Direction = "BOTH"
    ElseIf InStr(1, uDir, "DEP", vbBinaryCompare) > 0 Then
        m_Direction = "DEPENDENT"
    Else
        m_Direction = "PRECEDENT"
    End If

    If m_FilterMode = vbNullString Then m_FilterMode = "ALL"

    m_Tracer.StartTrace wb, targetRange, m_Direction, True, 1
    RenderTreeAndState 0, (Application.Visible And Not Test_Runner.IsRunning)

CleanExit:
    On Error Resume Next
    If Application.Visible Then Application.Cursor = xlDefault
    On Error GoTo 0
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "ConfigureExplorer", Err
    Resume CleanExit
End Sub

Public Sub SwitchMode(ByVal direction As String)
    Dim tracker As Object: Set tracker = Infra_Error.Track("SwitchMode")
    On Error GoTo ErrHandler

    If m_Tracer Is Nothing Or m_Workbook Is Nothing Then GoTo CleanExit
    Dim uDir As String
    uDir = UCase$(Trim$(direction))
    If uDir = "BOTH" Or uDir = "UNIFIED" Or uDir = vbNullString Then
        m_Direction = "BOTH"
    ElseIf InStr(1, uDir, "DEP", vbBinaryCompare) > 0 Then
        m_Direction = "DEPENDENT"
    Else
        m_Direction = "PRECEDENT"
    End If

    m_Tracer.SwitchDirection m_Workbook, m_Direction
    RenderTreeAndState 0, False
    FocusTreeList

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "SwitchMode", Err
    Resume CleanExit
End Sub

Public Sub SelectRowAndNavigate(ByVal rowIndex As Long, Optional ByVal performExcelJump As Boolean = True)
    Dim tracker As Object: Set tracker = Infra_Error.Track("SelectRowAndNavigate")
    On Error GoTo ErrHandler

    If m_VisibleNodes Is Nothing Then GoTo CleanExit
    If rowIndex < 0 Or rowIndex >= m_VisibleNodes.Count Then GoTo CleanExit

    m_SuppressEvents = True
    If Me.lstHotkeys.ListIndex <> rowIndex Then
        Me.lstHotkeys.ListIndex = rowIndex
    End If
    m_SuppressEvents = False

    Dim node As TraceTreeNode
    Set node = m_VisibleNodes(rowIndex + 1)
    UpdateInspectorForNode node

    If performExcelJump Then
        Dim targetRng As Range
        Set targetRng = m_Tracer.ResolveNodeRange(m_Workbook, node)
        If Not targetRng Is Nothing Then
            If m_HighlightEnabled Then
                m_Tracer.ApplyTemporaryHighlight targetRng
            End If
            JumpToRange targetRng
        ElseIf m_HighlightEnabled Then
            m_Tracer.ClearTemporaryHighlight
        End If
    End If

CleanExit:
    m_SuppressEvents = False
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "SelectRowAndNavigate", Err
    Resume CleanExit
End Sub

Public Sub ToggleSelectedNodeExpansion()
    Dim tracker As Object: Set tracker = Infra_Error.Track("ToggleSelectedNodeExpansion")
    On Error GoTo ErrHandler

    Dim node As TraceTreeNode
    Set node = GetSelectedNode()
    If node Is Nothing Then GoTo CleanExit
    If Not node.HasChildren Then GoTo CleanExit

    Dim savedId As String
    savedId = node.NodeId
    m_Tracer.ToggleNodeExpansion m_Workbook, savedId
    RenderTreeByNodeId savedId

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "ToggleSelectedNodeExpansion", Err
    Resume CleanExit
End Sub

Public Sub ReRootOnSelectedNode()
    Dim tracker As Object: Set tracker = Infra_Error.Track("ReRootOnSelectedNode")
    On Error GoTo ErrHandler

    Dim node As TraceTreeNode
    Set node = GetSelectedNode()
    If node Is Nothing Then GoTo CleanExit
    If node.NodeKind = "GROUP" Then
        ToggleSelectedNodeExpansion
        GoTo CleanExit
    End If

    Dim targetRng As Range
    Set targetRng = m_Tracer.ResolveNodeRange(m_Workbook, node)
    If targetRng Is Nothing Then GoTo CleanExit

    m_Tracer.StartTrace m_Workbook, targetRng, m_Direction, True, 1
    RenderTreeAndState 0, True

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "ReRootOnSelectedNode", Err
    Resume CleanExit
End Sub

Public Sub NavigateBack()
    Dim tracker As Object: Set tracker = Infra_Error.Track("NavigateBack")
    On Error GoTo ErrHandler

    If m_Tracer Is Nothing Or m_Workbook Is Nothing Then GoTo CleanExit
    If Not m_Tracer.CanGoBack Then GoTo CleanExit
    m_Tracer.StepBack m_Workbook
    If Not m_Tracer.CurrentRoot Is Nothing Then m_Direction = m_Tracer.CurrentRoot.Direction
    RenderTreeAndState 0, True

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "NavigateBack", Err
    Resume CleanExit
End Sub

Public Sub NavigateForward()
    Dim tracker As Object: Set tracker = Infra_Error.Track("NavigateForward")
    On Error GoTo ErrHandler

    If m_Tracer Is Nothing Or m_Workbook Is Nothing Then GoTo CleanExit
    If Not m_Tracer.CanGoForward Then GoTo CleanExit
    m_Tracer.StepForward m_Workbook
    If Not m_Tracer.CurrentRoot Is Nothing Then m_Direction = m_Tracer.CurrentRoot.Direction
    RenderTreeAndState 0, True

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "NavigateForward", Err
    Resume CleanExit
End Sub

Public Sub NavigateToInitialRoot()
    Dim tracker As Object: Set tracker = Infra_Error.Track("NavigateToInitialRoot")
    On Error GoTo ErrHandler

    If m_Tracer Is Nothing Or m_Workbook Is Nothing Then GoTo CleanExit
    m_Tracer.ReturnToInitialRoot m_Workbook
    If Not m_Tracer.CurrentRoot Is Nothing Then m_Direction = m_Tracer.CurrentRoot.Direction
    RenderTreeAndState 0, True

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "NavigateToInitialRoot", Err
    Resume CleanExit
End Sub

Public Sub ExpandVisibleDepth()
    Dim tracker As Object: Set tracker = Infra_Error.Track("ExpandVisibleDepth")
    On Error GoTo ErrHandler

    If m_Tracer Is Nothing Or m_Workbook Is Nothing Then GoTo CleanExit
    Dim selId As String
    Dim node As TraceTreeNode
    Set node = GetSelectedNode()
    If Not node Is Nothing Then selId = node.NodeId

    m_Tracer.ExpandAllToDepth m_Workbook, 3
    RenderTreeByNodeId selId

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "ExpandVisibleDepth", Err
    Resume CleanExit
End Sub

Public Sub CollapseToLevel1()
    Dim tracker As Object: Set tracker = Infra_Error.Track("CollapseToLevel1")
    On Error GoTo ErrHandler

    If m_Tracer Is Nothing Then GoTo CleanExit
    m_Tracer.CollapseAllBelowRoot
    RenderTreeAndState 0, False

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "CollapseToLevel1", Err
    Resume CleanExit
End Sub

Public Sub SetFilterMode(ByVal filterCode As String)
    Dim tracker As Object: Set tracker = Infra_Error.Track("SetFilterMode")
    On Error GoTo ErrHandler

    m_FilterMode = UCase$(Trim$(filterCode))
    If m_FilterMode = vbNullString Then m_FilterMode = "ALL"

    m_SuppressEvents = True
    Select Case m_FilterMode
        Case "INPUTS": m_CmbFilter.ListIndex = 1
        Case "ERRORS": m_CmbFilter.ListIndex = 2
        Case Else: m_CmbFilter.ListIndex = 0
    End Select
    m_SuppressEvents = False

    RenderTreeAndState 0, False
    FocusTreeList

CleanExit:
    m_SuppressEvents = False
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "SetFilterMode", Err
    Resume CleanExit
End Sub

Public Sub SetHighlightEnabled(ByVal enabledFlag As Boolean)
    Dim tracker As Object: Set tracker = Infra_Error.Track("SetHighlightEnabled")
    On Error GoTo ErrHandler

    m_HighlightEnabled = enabledFlag

    If m_Tracer Is Nothing Then GoTo CleanExit
    If enabledFlag Then
        Dim node As TraceTreeNode
        Set node = GetSelectedNode()
        If Not node Is Nothing Then
            Dim targetRng As Range
            Set targetRng = m_Tracer.ResolveNodeRange(m_Workbook, node)
            If Not targetRng Is Nothing Then m_Tracer.ApplyTemporaryHighlight targetRng
        End If
    Else
        m_Tracer.ClearTemporaryHighlight
    End If

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "SetHighlightEnabled", Err
    Resume CleanExit
End Sub

' --- Form Lifecycle ---

Private Sub UserForm_Initialize()
    On Error GoTo ErrHandler

    Set m_Tracer = New Infra_FormulaTracer
    Set m_VisibleNodes = New Collection
    m_Direction = "BOTH"
    m_FilterMode = "ALL"
    m_HighlightEnabled = True

    ' Hide inherited template controls except lstHotkeys and btnCancel
    On Error Resume Next
    Me.Controls("lblPrompt").Visible = False
    Me.Controls("btnOK").Visible = False
    On Error GoTo ErrHandler

    Me.Width = 286
    Me.Height = 475
    Me.StartUpPosition = 0
    Me.BackColor = RGB(245, 247, 250)
    PositionLeftMidway

    Dim innerW As Double
    innerW = Me.InsideWidth

    ' 1. Ultra-Tight Dark Header Banner (Title, Index Count, Inline Filter, Root Summary)
    Dim pnlBanner As Object
    Set pnlBanner = Me.Controls.Add("Forms.Frame.1", "pnlBanner")
    pnlBanner.Left = 0
    pnlBanner.Top = 0
    pnlBanner.Width = innerW
    pnlBanner.Height = 36
    pnlBanner.BackColor = RGB(30, 41, 59)
    pnlBanner.BorderStyle = 0
    pnlBanner.SpecialEffect = 0

    Dim lblTitle As Object
    Set lblTitle = pnlBanner.Controls.Add("Forms.Label.1", "lblTitle")
    lblTitle.Caption = "MODEL EXPLORER"
    lblTitle.Left = 8
    lblTitle.Top = 4
    lblTitle.Width = 98
    lblTitle.Height = 12
    lblTitle.ForeColor = RGB(255, 255, 255)
    lblTitle.Font.Name = "Segoe UI"
    lblTitle.Font.Bold = True
    lblTitle.Font.Size = 9

    Set m_LblIndexInfo = pnlBanner.Controls.Add("Forms.Label.1", "lblIndexInfo")
    m_LblIndexInfo.Caption = "Ready"
    m_LblIndexInfo.Left = innerW - 164
    m_LblIndexInfo.Top = 5
    m_LblIndexInfo.Width = 72
    m_LblIndexInfo.Height = 11
    m_LblIndexInfo.Font.Name = "Segoe UI"
    m_LblIndexInfo.Font.Size = 7.5
    m_LblIndexInfo.ForeColor = RGB(148, 163, 184)
    m_LblIndexInfo.TextAlign = 3 ' fmTextAlignRight

    Set m_CmbFilter = pnlBanner.Controls.Add("Forms.ComboBox.1", "cmbFilter")
    m_CmbFilter.Left = innerW - 88
    m_CmbFilter.Top = 3
    m_CmbFilter.Width = 82
    m_CmbFilter.Height = 15
    m_CmbFilter.Style = 2 ' fmStyleDropDownList
    m_CmbFilter.Font.Name = "Segoe UI"
    m_CmbFilter.Font.Size = 7.5
    m_SuppressEvents = True
    m_CmbFilter.AddItem "All Nodes"
    m_CmbFilter.AddItem "Inputs Only"
    m_CmbFilter.AddItem "Errors / Ext"
    m_CmbFilter.ListIndex = 0
    m_SuppressEvents = False

    Set m_LblRootSummary = pnlBanner.Controls.Add("Forms.Label.1", "lblRootSummary")
    m_LblRootSummary.Caption = "Select a cell to trace."
    m_LblRootSummary.Left = 8
    m_LblRootSummary.Top = 19
    m_LblRootSummary.Width = innerW - 16
    m_LblRootSummary.Height = 13
    m_LblRootSummary.ForeColor = RGB(203, 213, 225)
    m_LblRootSummary.Font.Name = "Segoe UI"
    m_LblRootSummary.Font.Size = 8

    ' 2. 2-Column Header Strip (Option A: Tree & Label | Value)
    Dim pnlCols As Object
    Set pnlCols = Me.Controls.Add("Forms.Frame.1", "pnlCols")
    pnlCols.Left = 4
    pnlCols.Top = 38
    pnlCols.Width = innerW - 8
    pnlCols.Height = 15
    pnlCols.BackColor = RGB(226, 232, 240)
    pnlCols.BorderStyle = 1
    pnlCols.SpecialEffect = 0

    AddHeaderLabel pnlCols, "Tree & Label", 4, 184
    AddHeaderLabel pnlCols, "Value", 192, 68

    ' 3. Tall Unified Interactive Tree ListBox (Sources + Used By)
    With Me.lstHotkeys
        .Visible = True
        .Left = 4
        .Top = 55
        .Width = innerW - 8
        .Height = 310
        .MultiSelect = 0
        .ListStyle = 0
        .ColumnCount = 2
        .ColumnWidths = "184 pt;64 pt"
        .IntegralHeight = False
        .Font.Name = "Segoe UI"
        .Font.Size = 8.5
    End With

    ' 5. Option A Detail Inspector (Location + Type | Breadcrumb | Full Formula)
    Set m_LblLocationType = Me.Controls.Add("Forms.Label.1", "lblLocationType")
    m_LblLocationType.Caption = ""
    m_LblLocationType.Left = 4
    m_LblLocationType.Top = 369
    m_LblLocationType.Width = innerW - 8
    m_LblLocationType.Height = 12
    m_LblLocationType.Font.Name = "Segoe UI"
    m_LblLocationType.Font.Bold = True
    m_LblLocationType.Font.Size = 8
    m_LblLocationType.ForeColor = RGB(15, 23, 42)

    Set m_LblBreadcrumb = Me.Controls.Add("Forms.Label.1", "lblBreadcrumb")
    m_LblBreadcrumb.Caption = ""
    m_LblBreadcrumb.Left = 4
    m_LblBreadcrumb.Top = 382
    m_LblBreadcrumb.Width = innerW - 8
    m_LblBreadcrumb.Height = 12
    m_LblBreadcrumb.Font.Name = "Segoe UI"
    m_LblBreadcrumb.Font.Size = 7.5
    m_LblBreadcrumb.ForeColor = RGB(30, 64, 175)

    Set m_TxtFormula = Me.Controls.Add("Forms.TextBox.1", "txtFormula")
    m_TxtFormula.Left = 4
    m_TxtFormula.Top = 396
    m_TxtFormula.Width = innerW - 8
    m_TxtFormula.Height = 36
    m_TxtFormula.MultiLine = True
    m_TxtFormula.WordWrap = True
    m_TxtFormula.Locked = True
    m_TxtFormula.ScrollBars = 2
    m_TxtFormula.Font.Name = "Consolas"
    m_TxtFormula.Font.Size = 8.5
    m_TxtFormula.BackColor = RGB(255, 255, 255)

    ' Keep btnCancel off-canvas with Cancel=True so Esc closes cleanly from any focused control
    With Me.btnCancel
        .Visible = True
        .Left = -200
        .Top = 0
        .Width = 10
        .Height = 10
        .Cancel = True
    End With

    Set m_LblStatus = Me.Controls.Add("Forms.Label.1", "lblStatus")
    m_LblStatus.Caption = ChrW$(8593) & ChrW$(8595) & " Jump | " & ChrW$(8594) & ChrW$(8592) & " Fold | Enter Focus | Bksp/Alt+" & ChrW$(8594) & " Hist | Esc"
    m_LblStatus.Left = 4
    m_LblStatus.Top = 435
    m_LblStatus.Width = innerW - 8
    m_LblStatus.Height = 11
    m_LblStatus.Font.Name = "Segoe UI"
    m_LblStatus.Font.Size = 7
    m_LblStatus.ForeColor = RGB(100, 116, 139)

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "UI_ModelExplorer.UserForm_Initialize", Err
    Resume CleanExit
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    On Error Resume Next
    If Not m_Tracer Is Nothing Then m_Tracer.ClearTemporaryHighlight
    On Error GoTo 0
End Sub

Private Sub UserForm_Terminate()
    On Error Resume Next
    If Not m_Tracer Is Nothing Then m_Tracer.ClearTemporaryHighlight
    On Error GoTo 0
End Sub

' --- Control Event Handlers ---

Private Sub btnCancel_Click()
    On Error GoTo ErrHandler
    Unload Me
CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "UI_ModelExplorer.btnCancel_Click", Err
    Resume CleanExit
End Sub

Private Sub m_CmbFilter_Change()
    On Error GoTo ErrHandler
    If m_SuppressEvents Then Exit Sub
    Select Case m_CmbFilter.ListIndex
        Case 1: SetFilterMode "INPUTS"
        Case 2: SetFilterMode "ERRORS"
        Case Else: SetFilterMode "ALL"
    End Select
CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "UI_ModelExplorer.m_CmbFilter_Change", Err
    Resume CleanExit
End Sub

Private Sub lstHotkeys_Click()
    On Error GoTo ErrHandler
    If m_SuppressEvents Or m_IgnoreKeyClick Then Exit Sub
    If Me.lstHotkeys.ListIndex >= 0 Then
        SelectRowAndNavigate Me.lstHotkeys.ListIndex, True
    End If
CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "UI_ModelExplorer.lstHotkeys_Click", Err
    Resume CleanExit
End Sub

Private Sub lstHotkeys_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    On Error GoTo ErrHandler
    Cancel = True
    ToggleSelectedNodeExpansion
CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "UI_ModelExplorer.lstHotkeys_DblClick", Err
    Resume CleanExit
End Sub

Private Sub lstHotkeys_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    On Error GoTo ErrHandler
    Select Case KeyCode
        Case vbKeyUp, vbKeyDown
            m_IgnoreKeyClick = True
        Case vbKeyRight
            KeyCode = 0
            If (Shift And 4) <> 0 Then
                NavigateForward
            Else
                HandleRightArrow
            End If
        Case vbKeyLeft
            KeyCode = 0
            If (Shift And 4) <> 0 Then
                NavigateBack
            Else
                HandleLeftArrow
            End If
        Case vbKeySpace
            KeyCode = 0
            ToggleSelectedNodeExpansion
        Case vbKeyReturn
            KeyCode = 0
            ReRootOnSelectedNode
        Case vbKeyBack
            KeyCode = 0
            If (Shift And 1) <> 0 Then
                NavigateForward
            Else
                NavigateBack
            End If
        Case vbKeyEscape
            KeyCode = 0
            Unload Me
    End Select
CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "UI_ModelExplorer.lstHotkeys_KeyDown", Err
    Resume CleanExit
End Sub

Private Sub lstHotkeys_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
        m_IgnoreKeyClick = False
        If Me.lstHotkeys.ListIndex >= 0 Then
            SelectRowAndNavigate Me.lstHotkeys.ListIndex, True
        End If
    End If
End Sub

' --- UI Rendering & Helper Routines ---

Private Sub RenderTreeAndState(ByVal selectIdx As Long, ByVal jumpToSelected As Boolean)
    Dim rowList As Collection
    Set rowList = m_Tracer.GetVisibleRows(m_FilterMode)

    Set m_VisibleNodes = New Collection
    m_SuppressEvents = True
    Me.lstHotkeys.Clear

    Dim i As Long
    For i = 1 To rowList.Count
        Dim rData As Variant
        rData = rowList(i)
        Dim nodeObj As TraceTreeNode
        Set nodeObj = rData(0)
        m_VisibleNodes.Add nodeObj

        Me.lstHotkeys.AddItem CStr(rData(1))
        Dim rowIdx As Long
        rowIdx = Me.lstHotkeys.ListCount - 1
        Me.lstHotkeys.List(rowIdx, 1) = CStr(rData(3))
    Next i

    If Me.lstHotkeys.ListCount > 0 Then
        If selectIdx < 0 Or selectIdx >= Me.lstHotkeys.ListCount Then selectIdx = 0
        Me.lstHotkeys.ListIndex = selectIdx
    End If
    m_SuppressEvents = False

    UpdateHeaderAndButtons

    If Me.lstHotkeys.ListIndex >= 0 Then
        SelectRowAndNavigate Me.lstHotkeys.ListIndex, jumpToSelected
    Else
        m_LblLocationType.Caption = ""
        m_LblBreadcrumb.Caption = ""
        m_TxtFormula.Text = "(No matching nodes for current filter)"
    End If
End Sub

Private Sub RenderTreeByNodeId(ByVal nodeId As String)
    Dim rowList As Collection
    Set rowList = m_Tracer.GetVisibleRows(m_FilterMode)

    Dim targetIdx As Long
    targetIdx = 0
    Dim i As Long
    For i = 1 To rowList.Count
        Dim rData As Variant
        rData = rowList(i)
        Dim nObj As TraceTreeNode
        Set nObj = rData(0)
        If nObj.NodeId = nodeId Then
            targetIdx = i - 1
            Exit For
        End If
    Next i

    RenderTreeAndState targetIdx, False
End Sub

Private Sub UpdateHeaderAndButtons()
    Dim root As TraceTreeNode
    Set root = m_Tracer.CurrentRoot
    If Not root Is Nothing Then
        Dim lblPart As String
        lblPart = IIf(root.ContextLabel <> vbNullString, root.ContextLabel & "  |  ", vbNullString)
        If m_Direction = "BOTH" Then
            m_LblRootSummary.Caption = lblPart & root.LocationText & " = " & root.DisplayValue
        Else
            Dim modeTag As String
            modeTag = IIf(m_Direction = "PRECEDENT", "Precedents of ", "Dependents of ")
            m_LblRootSummary.Caption = modeTag & lblPart & root.LocationText & " = " & root.DisplayValue
        End If
    End If

    Dim idxObj As Infra_DependencyIndex
    Set idxObj = m_Tracer.DependencyIndex
    If idxObj.WasCancelled Then
        m_LblIndexInfo.Caption = "Partial (Esc)"
    ElseIf idxObj.IsBuilt Then
        m_LblIndexInfo.Caption = idxObj.IndexedFormulaCount & "f/" & idxObj.IndexedSheetCount & "s" & IIf(idxObj.IsPartial, "+", vbNullString)
    Else
        m_LblIndexInfo.Caption = "-"
    End If
End Sub

Private Sub UpdateInspectorForNode(ByVal node As TraceTreeNode)
    If node Is Nothing Then Exit Sub
    If node.NodeKind = "GROUP" Then
        Dim root As TraceTreeNode
        Set root = m_Tracer.CurrentRoot
        If Not root Is Nothing Then
            m_LblLocationType.Caption = root.LocationText & "  |  [" & root.NodeKind & "]  |  " & node.ContextLabel
        Else
            m_LblLocationType.Caption = node.ContextLabel
        End If
    Else
        Dim badge As String
        badge = "[" & node.NodeKind & "]"
        If node.NoteText <> vbNullString And node.NodeKind <> "CIRCULAR" Then
            badge = badge & " (" & node.NoteText & ")"
        End If
        m_LblLocationType.Caption = node.LocationText & "  |  " & badge
    End If
    m_LblBreadcrumb.Caption = m_Tracer.GetNodeBreadcrumbPath(node)

    If node.FormulaText <> vbNullString Then
        m_TxtFormula.Text = node.FormulaText
    ElseIf node.NodeKind = "INPUT" Then
        m_TxtFormula.Text = "[Input] " & node.DisplayValue & " (" & node.LocationText & ")"
    Else
        m_TxtFormula.Text = node.LocationText & "  " & node.DisplayValue
    End If
End Sub

Private Sub PositionLeftMidway()
    On Error Resume Next
    If Not Application.Visible Then Exit Sub
    If Application.WindowState = xlMinimized Then Exit Sub
    Dim targetLeft As Double
    Dim targetTop As Double
    targetLeft = Application.Left + Application.Width * 0.06
    If targetLeft < 24 Then targetLeft = 24
    targetTop = Application.Top + 120
    If targetTop < 40 Then targetTop = 40
    Me.Left = targetLeft
    Me.Top = targetTop
    On Error GoTo 0
End Sub

Private Sub HandleRightArrow()
    Dim node As TraceTreeNode
    Set node = GetSelectedNode()
    If node Is Nothing Then Exit Sub
    If Not node.HasChildren Then Exit Sub

    If Not node.IsExpanded Then
        m_Tracer.ToggleNodeExpansion m_Workbook, node.NodeId
        RenderTreeByNodeId node.NodeId
    ElseIf node.Children.Count > 0 Then
        Dim nextIdx As Long
        nextIdx = Me.lstHotkeys.ListIndex + 1
        If nextIdx < Me.lstHotkeys.ListCount Then
            SelectRowAndNavigate nextIdx, True
        End If
    End If
End Sub

Private Sub HandleLeftArrow()
    Dim node As TraceTreeNode
    Set node = GetSelectedNode()
    If node Is Nothing Then Exit Sub

    If node.HasChildren And node.IsExpanded Then
        m_Tracer.ToggleNodeExpansion m_Workbook, node.NodeId
        RenderTreeByNodeId node.NodeId
    ElseIf node.ParentNodeId <> vbNullString Then
        Dim parentId As String
        parentId = node.ParentNodeId
        RenderTreeByNodeId parentId
    End If
End Sub

Private Function GetSelectedNode() As TraceTreeNode
    If m_VisibleNodes Is Nothing Then Exit Function
    Dim idx As Long
    idx = Me.lstHotkeys.ListIndex
    If idx >= 0 And idx < m_VisibleNodes.Count Then
        Set GetSelectedNode = m_VisibleNodes(idx + 1)
    End If
End Function

Private Sub JumpToRange(ByVal targetRng As Range)
    If targetRng Is Nothing Then Exit Sub
    If Not Application.Visible Or Test_Runner.IsRunning Then Exit Sub

    Dim ws As Worksheet
    Set ws = targetRng.Worksheet
    If ws.Visible <> xlSheetVisible Then
        m_LblStatus.Caption = "Sheet '" & ws.Name & "' is hidden; displaying formula details without sheet activation."
        Exit Sub
    End If

    On Error Resume Next
    If StrComp(ActiveWorkbook.Name, ws.Parent.Name, vbTextCompare) <> 0 Then
        ws.Parent.Activate
    End If
    Application.GoTo targetRng, False
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub FocusTreeList()
    On Error Resume Next
    If Me.Visible And Me.lstHotkeys.Visible And Me.lstHotkeys.Enabled Then
        Me.lstHotkeys.SetFocus
    End If
    On Error GoTo 0
End Sub

Private Sub AddHeaderLabel(ByVal parentFrame As Object, ByVal captionText As String, ByVal leftPos As Double, ByVal widthVal As Double)
    Dim lbl As Object
    Set lbl = parentFrame.Controls.Add("Forms.Label.1")
    lbl.Caption = captionText
    lbl.Left = leftPos
    lbl.Top = 1
    lbl.Width = widthVal
    lbl.Height = 13
    lbl.Font.Name = "Segoe UI"
    lbl.Font.Bold = True
    lbl.Font.Size = 8
    lbl.ForeColor = RGB(30, 41, 59)
End Sub
