VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FeatCmd_UnmergeFill"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements ICommand

' @Module: FeatCmd_UnmergeFill
' @Category: Feature
' @Description: Unmerges cells and fills the top-left value across the unmerged area.
' @ManagedBy: BeaverAddin Agent
' @Dependencies: ICommand, ICommandContext, ActionContext, CommandExecutionPolicy, CommandValidationResult, Infra_CommandSupport, Infra_Error, Infra_Undo, Infra_Progress, Infra_Interaction

Private Property Get ICommand_ExecutionPolicy() As CommandExecutionPolicy
    Set ICommand_ExecutionPolicy = Infra_CommandSupport.PolicyBulkWrite()
End Property

Private Function ICommand_Validate(ByVal context As ICommandContext) As CommandValidationResult
    Set ICommand_Validate = Infra_CommandSupport.ValidateCanModifySelection(context)
End Function

Private Sub ICommand_Execute(ByVal context As ICommandContext)
    Dim tracker As Object: Set tracker = Infra_Error.Track("UnmergeFill.Execute")
    On Error GoTo ErrHandler

    Dim ctx As ActionContext
    Dim selRange As Range
    Dim ws As Worksheet
    Dim unmergeCount As Long

    Set ctx = Infra_CommandSupport.ActionContextFromCommandContext(context)
    If ctx Is Nothing Then GoTo CleanExit

    If Not Infra_CommandSupport.HasRangeSelectionInContext(ctx) Then
        GoTo CleanExit
    End If

    Set selRange = ctx.SelectionRange
    Set ws = ctx.WorksheetRef
    If ws Is Nothing Or selRange Is Nothing Then GoTo CleanExit

    ' Restrict selection to UsedRange for safety
    Set selRange = Infra_CommandSupport.GetSafeProcessingRange(selRange, 50000, True)
    If selRange Is Nothing Then GoTo CleanExit

    ' Fast single-COM check before scanning
    Dim hasMerged As Boolean
    Dim mergeState As Variant
    mergeState = selRange.MergeCells
    If IsNull(mergeState) Then
        hasMerged = True
    Else
        hasMerged = CBool(mergeState)
    End If

    If Not hasMerged Then
        Infra_Interaction.ShowInfo "No merged cells found in the selected range.", "Unmerge FillDown"
        GoTo CleanExit
    End If

    ' Collect all unique MergeAreas via divide-and-conquer (eliminates slow Application.FindFormat loops)
    Dim mergedAreas As Collection
    Set mergedAreas = Infra_CommandSupport.CollectMergedAreas(selRange)
    If mergedAreas Is Nothing Then GoTo CleanExit

    unmergeCount = mergedAreas.Count
    If unmergeCount = 0 Then
        Infra_Interaction.ShowInfo "No merged cells found in the selected range.", "Unmerge FillDown"
        GoTo CleanExit
    End If

    ' Determine Undo range covering all affected merged areas
    Dim undoRange As Range
    If unmergeCount = 1 Then
        Set undoRange = mergedAreas(1)
    Else
        Set undoRange = BuildUndoRange(selRange, mergedAreas)
    End If

    ' Save in-memory undo snapshot (avoids cross-workbook clipboard copy for <=20,000 cells)
    If Not Infra_Undo.SaveStateOrConfirm(undoRange, "Unmerge FillDown", UndoCaptureMergeAndValues) Then GoTo CleanExit

    If unmergeCount = 1 Then
        Dim singleArea As Range
        Set singleArea = mergedAreas(1)
        FillSingleUnmergedArea singleArea
    Else
        Infra_Progress.StartProgress "Unmerging & Filling", unmergeCount

        ' 1. Snapshot top-left values/formulas BEFORE unmerging
        Dim hasFormulas() As Boolean
        Dim formulaStrs() As String
        Dim values() As Variant
        Dim areaRefs() As Range
        ReDim hasFormulas(1 To unmergeCount)
        ReDim formulaStrs(1 To unmergeCount)
        ReDim values(1 To unmergeCount)
        ReDim areaRefs(1 To unmergeCount)

        Dim i As Long
        Dim mArea As Range
        Dim topLeft As Range
        For i = 1 To unmergeCount
            Set mArea = mergedAreas(i)
            Set areaRefs(i) = mArea
            Set topLeft = mArea.Cells(1, 1)

            hasFormulas(i) = topLeft.HasFormula
            If hasFormulas(i) Then
                formulaStrs(i) = CStr(topLeft.Formula2)
            Else
                values(i) = topLeft.Value
            End If
        Next i

        ' 2. Batch UnMerge in consolidated Union calls (eliminates per-cell layout rebuilds)
        Dim unmergeBatch As Range
        Dim addrList As String
        Dim flushed As Boolean
        Dim flushCount As Long
        For i = 1 To unmergeCount
            Set unmergeBatch = Infra_CommandSupport.AccumulateUnion(unmergeBatch, ws, addrList, areaRefs(i).Address(False, False), False, flushed)
            If flushed Then
                flushCount = flushCount + 1
                If flushCount >= 15 And Not unmergeBatch Is Nothing Then
                    unmergeBatch.UnMerge
                    Set unmergeBatch = Nothing
                    flushCount = 0
                End If
            End If
        Next i
        Set unmergeBatch = Infra_CommandSupport.AccumulateUnion(unmergeBatch, ws, addrList, vbNullString, True)
        If Not unmergeBatch Is Nothing Then
            unmergeBatch.UnMerge
        End If

        ' 3. Fill unmerged areas with cooperative UI yielding
        For i = 1 To unmergeCount
            Set mArea = areaRefs(i)
            If hasFormulas(i) Then
                mArea.Formula2 = formulaStrs(i)
            Else
                mArea.Value = values(i)
            End If

            If Not Infra_Progress.YieldIfDue(i) Then Exit For
        Next i

        Infra_Progress.EndProgress
    End If

    If unmergeCount > 0 Then
        Infra_Interaction.ShowInfo "Successfully unmerged and filled " & unmergeCount & " areas.", "Unmerge FillDown"
    Else
        Infra_Interaction.ShowInfo "No merged cells were processed.", "Unmerge FillDown"
    End If

CleanExit:
    Exit Sub

ErrHandler:
    Infra_Progress.EndProgress
    Infra_Error.HandleError "UnmergeFill.Execute", Err
    Resume CleanExit
End Sub

Private Sub FillSingleUnmergedArea(ByVal mArea As Range)
    Dim topLeft As Range
    Set topLeft = mArea.Cells(1, 1)

    Dim hasFormula As Boolean
    Dim formulaStr As String
    Dim val As Variant

    hasFormula = topLeft.HasFormula
    If hasFormula Then
        formulaStr = CStr(topLeft.Formula2)
    Else
        val = topLeft.Value
    End If

    mArea.UnMerge

    If hasFormula Then
        mArea.Formula2 = formulaStr
    Else
        mArea.Value = val
    End If
End Sub

Private Function BuildUndoRange(ByVal selRange As Range, ByVal mergedAreas As Collection) As Range
    Dim result As Range
    Set result = selRange

    Dim minRow As Long, maxRow As Long, minCol As Long, maxCol As Long
    If selRange.Areas.Count = 1 Then
        minRow = selRange.Row
        maxRow = minRow + selRange.Rows.Count - 1
        minCol = selRange.Column
        maxCol = minCol + selRange.Columns.Count - 1
    End If

    Dim mArea As Range
    For Each mArea In mergedAreas
        If selRange.Areas.Count > 1 Then
            Set result = Application.Union(result, mArea)
        Else
            If mArea.Row < minRow Or (mArea.Row + mArea.Rows.Count - 1) > maxRow Or _
               mArea.Column < minCol Or (mArea.Column + mArea.Columns.Count - 1) > maxCol Then
                Set result = Application.Union(result, mArea)
            End If
        End If
    Next mArea

    Set BuildUndoRange = result
End Function
