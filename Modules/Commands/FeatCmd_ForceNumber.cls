VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FeatCmd_ForceNumber"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements ICommand
Implements IBatchProcessor
Implements ICellTransformer

' @Module: FeatCmd_ForceNumber
' @Category: Feature
' @Description: Forces text-formatted numbers in the selection to become actual numeric values.
' @ManagedBy: BeaverAddin Agent
' @Dependencies: ICommand, IBatchProcessor, ICellTransformer, ActionContext, Infra_Error, Infra_Undo, Infra_Progress, Infra_Interaction, Infra_Config

Private m_PrecomputedTextCells As Range

Private Property Get ICommand_ExecutionPolicy() As CommandExecutionPolicy
    Set ICommand_ExecutionPolicy = Infra_CommandSupport.PolicyBulkWrite()
End Property

Private Function ICommand_Validate(ByVal context As ICommandContext) As CommandValidationResult
    Set ICommand_Validate = Infra_CommandSupport.ValidateCanModifySelection(context)
End Function

Private Sub ICommand_Execute(ByVal context As ICommandContext)
    Dim tracker As Object: Set tracker = Infra_Error.Track("ForceNumber.Execute")
    On Error GoTo ErrHandler

    Dim ctx As ActionContext
    Set ctx = Infra_CommandSupport.ActionContextFromCommandContext(context)
    If ctx Is Nothing Then GoTo CleanExit
    If ctx.WorksheetRef Is Nothing Or ctx.WorkbookRef Is Nothing Then GoTo CleanExit

    Dim safeRange As Range
    Set safeRange = Infra_CommandSupport.GetSafeProcessingRange(ctx.SelectionRange, 100000, False)
    If safeRange Is Nothing Then GoTo ShowNoChanges

    ' Fast pre-check: skip Undo snapshot and batch engine if selection has zero constant text cells
    Dim textCells As Range
    If safeRange.CountLarge = 1 Then
        If Not safeRange.HasFormula Then
            If VarType(safeRange.Value2) = vbString Then
                Set textCells = safeRange
            End If
        End If
    Else
        On Error Resume Next
        Set textCells = safeRange.SpecialCells(xlCellTypeConstants, xlTextValues)
        On Error GoTo ErrHandler
    End If

    If textCells Is Nothing Then GoTo ShowNoChanges

    Set m_PrecomputedTextCells = textCells

    ' Narrow Undo capture to constant text cells when area count is small to avoid scanning unrelated numeric/formula columns
    Dim execCtx As ActionContext
    If textCells.Areas.Count <= 40 And textCells.Cells.CountLarge < safeRange.Cells.CountLarge Then
        Set execCtx = New ActionContext
        Set execCtx.WorkbookRef = ctx.WorkbookRef
        Set execCtx.WorksheetRef = ctx.WorksheetRef
        Set execCtx.WindowRef = ctx.WindowRef
        Set execCtx.ActiveCellRef = ctx.ActiveCellRef
        Set execCtx.SelectionRef = textCells
        Set execCtx.SelectionRange = textCells
        execCtx.SelectionTypeName = "Range"
        execCtx.HasRangeSelection = True
    Else
        Set execCtx = ctx
    End If

    Dim totalProcessed As Long
    ' Use lightweight in-memory value+format undo instead of cross-workbook clipboard copy
    totalProcessed = Infra_BatchProcessor.Execute(execCtx, TargetScopeSelection, Me, "Convert Text to Number", False, UndoCaptureValueAndFormat)

    If totalProcessed > 0 Then
        Infra_Interaction.ShowInfo "Successfully converted " & totalProcessed & " cells to numbers.", "Convert Text to Number"
    Else
ShowNoChanges:
        Infra_Interaction.ShowInfo "No cells required conversion.", "Convert Text to Number"
    End If

CleanExit:
    Set m_PrecomputedTextCells = Nothing
    Exit Sub

ErrHandler:
    Set m_PrecomputedTextCells = Nothing
    Infra_Error.HandleError "ForceNumber.Execute", Err
    Resume CleanExit
End Sub

Private Function IBatchProcessor_ProcessRange(ByVal targetRange As Range) As Long
    IBatchProcessor_ProcessRange = Infra_CommandSupport.ProcessRangeUnified(targetRange, Me, xlTextValues, True, m_PrecomputedTextCells)
End Function

Private Function IBatchProcessor_ProcessWorksheet(ByVal ws As Worksheet) As Long
    IBatchProcessor_ProcessWorksheet = 0
End Function

Private Function ICellTransformer_TransformCell( _
    ByVal rawValue As Variant, _
    ByVal currentFormat As String, _
    ByRef outValue As Variant, _
    ByRef outFormat As String) As Boolean

    Dim outNum As Variant
    If Infra_ValueConversion.TryConvertToNumber(rawValue, outNum) Then
        outValue = outNum
        If currentFormat = "__MIXED__" Then
            outFormat = "__FORCE_GENERAL_IF_TEXT__"
        ElseIf InStr(1, currentFormat, "@") > 0 Or LCase$(currentFormat) = "text" Then
            outFormat = "General"
        Else
            outFormat = currentFormat
        End If
        ICellTransformer_TransformCell = True
    Else
        ICellTransformer_TransformCell = False
    End If
End Function
