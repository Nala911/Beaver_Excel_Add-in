VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FeatCmd_BankStatementCleaner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' @Module: FeatCmd_BankStatementCleaner
' @Category: Feature
' @Description: Cleans downloaded bank statements for Zoho Books import by trimming rows outside Column E data range and saving.
' @ManagedBy: BeaverAddin Agent
' @Dependencies: ICommand, ICommandContext, Infra_Error, Infra_CommandSupport, Infra_Interaction, ActionContext

Implements ICommand

Private Property Get ICommand_ExecutionPolicy() As CommandExecutionPolicy
    Set ICommand_ExecutionPolicy = Infra_CommandSupport.CreateExecutionPolicy( _
        screenUpdating:=False, _
        enableEvents:=False, _
        displayAlerts:=True, _
        calculation:=Application.Calculation)
End Property

Private Function ICommand_Validate(ByVal context As ICommandContext) As CommandValidationResult
    Dim tracker As Object: Set tracker = Infra_Error.Track("BankStatementCleaner.Validate")
    On Error GoTo ErrHandler

    Dim result As CommandValidationResult
    Set result = Infra_CommandSupport.ValidateHasWorksheet(context)
    If Not result.IsExecutable Then
        Set ICommand_Validate = result
        Exit Function
    End If

    Set result = Infra_CommandSupport.ValidateActiveWorkbookNotAddin(context, "Bank Statement Cleaner")
    If Not result.IsExecutable Then
        Set ICommand_Validate = result
        Exit Function
    End If

    Set result = Infra_CommandSupport.ValidateWorksheetNotProtected(context, "Cannot clean bank statement on a protected worksheet. Please unprotect the sheet and try again.")
    If Not result.IsExecutable Then
        Set ICommand_Validate = result
        Exit Function
    End If

    Set ICommand_Validate = Infra_CommandSupport.ValidationSuccess()

CleanExit:
    Exit Function

ErrHandler:
    Infra_Error.HandleError "BankStatementCleaner.Validate", Err
    Set ICommand_Validate = Infra_CommandSupport.ValidationFailure("The bank statement cleaner cannot run right now.")
    Resume CleanExit
End Function

Private Sub ICommand_Execute(ByVal context As ICommandContext)
    Dim tracker As Object: Set tracker = Infra_Error.Track("BankStatementCleaner.Execute")
    On Error GoTo ErrHandler

    Dim ctx As ActionContext
    Set ctx = Infra_CommandSupport.ActionContextFromCommandContext(context)
    If ctx Is Nothing Then GoTo CleanExit

    Dim ws As Worksheet
    Set ws = ctx.WorksheetRef
    If ws Is Nothing Then GoTo CleanExit

    Dim wb As Workbook
    Set wb = ws.Parent
    If Not wb Is Nothing Then
        If wb.ReadOnly Then
            Infra_Interaction.ShowWarning "The active workbook is Read-Only and cannot be saved in place.", "Bank Statement Cleaner"
            GoTo CleanExit
        End If
    End If

    Dim wbName As String
    If Not wb Is Nothing Then wbName = wb.Name

    Dim cleaned As Boolean
    cleaned = CleanBankStatementSheet(ws, True)
    If Not cleaned Then GoTo CleanExit

    ' Automatically close the cleaned & saved workbook in a deferred manner so Excel doesn't lock it for Zoho Books import
    ' If this was the only user workbook open, quit Excel completely so no empty window/skeleton remains.
    If Not wb Is Nothing Then
        Infra_CommandSupport.ScheduleWorkbookClose wb, quitIfLast:=True
    End If

CleanExit:
    Exit Sub

ErrHandler:
    Infra_Error.HandleError "BankStatementCleaner.Execute", Err
    Resume CleanExit
End Sub

Public Function CleanBankStatementSheet(ByVal ws As Worksheet, Optional ByVal doSave As Boolean = True) As Boolean
    Dim tracker As Object: Set tracker = Infra_Error.Track("CleanBankStatementSheet")
    On Error GoTo ErrHandler

    CleanBankStatementSheet = False
    If ws Is Nothing Then GoTo CleanExit

    Dim lastCandidateRow As Long
    lastCandidateRow = ws.Cells(ws.Rows.Count, 5).End(xlUp).Row

    Dim firstRow As Long: firstRow = 0
    Dim lastRow As Long: lastRow = 0

    If lastCandidateRow = 1 Then
        If HasData(ws.Cells(1, 5).Value) Then
            firstRow = 1
            lastRow = 1
        End If
    ElseIf lastCandidateRow > 1 Then
        Dim vals As Variant
        vals = ws.Range(ws.Cells(1, 5), ws.Cells(lastCandidateRow, 5)).Value
        
        Dim r As Long
        For r = 1 To lastCandidateRow
            If HasData(vals(r, 1)) Then
                firstRow = r
                Exit For
            End If
        Next r

        For r = lastCandidateRow To 1 Step -1
            If HasData(vals(r, 1)) Then
                lastRow = r
                Exit For
            End If
        Next r
    End If

    If firstRow = 0 Then
        Infra_Interaction.ShowWarning "No data was found in column E (5th column) of the active sheet.", "Bank Statement Cleaner"
        GoTo CleanExit
    End If

    Dim sheetLastRow As Long
    sheetLastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    
    Dim maxRow As Long
    On Error Resume Next
    maxRow = ws.Cells.SpecialCells(xlCellTypeLastCell).Row
    On Error GoTo ErrHandler
    
    If maxRow < sheetLastRow Then maxRow = sheetLastRow
    If maxRow < lastRow Then maxRow = lastRow

    ' 1. Delete rows after lastRow first (prevents index shifting of top rows)
    If maxRow > lastRow Then
        ws.Rows((lastRow + 1) & ":" & maxRow).Delete
    End If

    ' 2. Delete rows before firstRow
    If firstRow > 1 Then
        ws.Rows("1:" & (firstRow - 1)).Delete
    End If

    ' 3. Save workbook in place if requested
    If doSave Then
        Dim wb As Workbook
        Set wb = ws.Parent
        If Not wb Is Nothing Then
            If Len(wb.Path) > 0 Then
                Dim prevAlerts As Boolean
                prevAlerts = Application.DisplayAlerts
                On Error Resume Next
                Application.DisplayAlerts = False
                wb.Save
                Application.DisplayAlerts = prevAlerts
                If Err.Number <> 0 Then
                    Dim saveErrDesc As String: saveErrDesc = Err.Description
                    On Error GoTo ErrHandler
                    Infra_Interaction.ShowWarning "Bank statement was cleaned, but could not be saved in place: " & saveErrDesc, "Bank Statement Cleaner"
                    CleanBankStatementSheet = False
                    GoTo CleanExit
                End If
                On Error GoTo ErrHandler
            Else
                Dim prevAlertsNew As Boolean
                prevAlertsNew = Application.DisplayAlerts
                Application.DisplayAlerts = True
                Dim savedAs As Boolean
                savedAs = Application.Dialogs(xlDialogSaveAs).Show
                Application.DisplayAlerts = prevAlertsNew
                If Not savedAs Then
                    Infra_Interaction.ShowWarning "Bank statement was cleaned, but the workbook was not saved.", "Bank Statement Cleaner"
                    CleanBankStatementSheet = False
                    GoTo CleanExit
                End If
            End If
        End If
    End If

    CleanBankStatementSheet = True

CleanExit:
    Exit Function

ErrHandler:
    Infra_Error.HandleError "CleanBankStatementSheet", Err
    CleanBankStatementSheet = False
    Resume CleanExit
End Function

Private Function HasData(ByVal val As Variant) As Boolean
    If IsError(val) Then
        HasData = True
    ElseIf IsEmpty(val) Or IsNull(val) Then
        HasData = False
    Else
        HasData = (Len(Trim$(CStr(val))) > 0)
    End If
End Function
