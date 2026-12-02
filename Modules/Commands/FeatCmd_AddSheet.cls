VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FeatCmd_AddSheet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements ICommand

' @Module: FeatCmd_AddSheet
' @Category: Feature
' @Description: Adds worksheets from external workbooks into the active workbook (Copy or Cut).
' @Dependencies: ActionContext, CommandExecutionPolicy, CommandValidationResult, ICommand, ICommandContext, Infra_AppState, Infra_AppStateGuard, Infra_CommandSupport, Infra_Error, Infra_Interaction

Private Property Get ICommand_ExecutionPolicy() As CommandExecutionPolicy
    Set ICommand_ExecutionPolicy = Infra_CommandSupport.PolicyInteractiveUI()
End Property

Private Function ICommand_Validate(ByVal context As ICommandContext) As CommandValidationResult
    Set ICommand_Validate = Infra_CommandSupport.ValidateHasWorkbook(context)
End Function

Private Sub ICommand_Execute(ByVal context As ICommandContext)
    Dim tracker As Object: Set tracker = Infra_Error.Track("AddSheet.Execute")
    On Error GoTo ErrHandler

    Dim ctx As ActionContext
    Set ctx = Infra_CommandSupport.ActionContextFromCommandContext(context)
    If ctx Is Nothing Then GoTo CleanExit

    Dim targetWB As Workbook
    Set targetWB = ctx.WorkbookRef
    If targetWB Is Nothing Then GoTo CleanExit

    ' --- Step 1: Prompt Copy vs Cut Option ---
    Dim modeOptions As Variant
    modeOptions = Array("Copy", "Cut")

    Dim selectedMode As String
    If Not Infra_Interaction.PromptOption( _
        "Do you want to Copy or Cut sheets from another workbook?", _
        "Add Sheet", _
        "Copy", _
        modeOptions, _
        selectedMode, _
        "AddSheetMode") Then
        GoTo CleanExit
    End If

    ' --- Step 2: Open File Picker for Source Workbook ---
    Dim sourceFilePath As String
    If Not Infra_Interaction.PromptOpenPath( _
        "Select Source Excel Workbook", _
        "", _
        "Excel Files (*.xlsx; *.xlsm; *.xlsb; *.xls), *.xlsx; *.xlsm; *.xlsb; *.xls", _
        sourceFilePath) Then
        GoTo CleanExit
    End If

    If UCase$(Trim$(sourceFilePath)) = UCase$(Trim$(targetWB.FullName)) Then
        Infra_Interaction.ShowWarning "Cannot add sheets from the active workbook into itself.", "Add Sheet"
        GoTo CleanExit
    End If

    ' --- Step 3: Open Source Workbook ---
    Dim guard As New Infra_AppStateGuard
    guard.ApplySilent
    Dim sourceWB As Workbook

    On Error Resume Next
    Set sourceWB = Workbooks.Open(Filename:=sourceFilePath, ReadOnly:=False)
    On Error GoTo ErrHandler

    If sourceWB Is Nothing Then
        Infra_Interaction.ShowCritical "Failed to open selected Excel workbook.", "Add Sheet"
        GoTo CleanExit
    End If

    ' --- Step 4: Build Sheet List & Prompt Multi-Option ---
    Dim sheetCount As Long
    sheetCount = sourceWB.Worksheets.Count

    If sheetCount = 0 Then
        Infra_Interaction.ShowWarning "The selected workbook contains no worksheets.", "Add Sheet"
        sourceWB.Close SaveChanges:=False
        GoTo CleanExit
    End If

    Dim sheetNames() As String
    ReDim sheetNames(0 To sheetCount - 1)

    Dim defaultChecked() As Boolean
    ReDim defaultChecked(0 To sheetCount - 1)

    Dim i As Long
    For i = 1 To sheetCount
        sheetNames(i - 1) = sourceWB.Worksheets(i).Name
        defaultChecked(i - 1) = True ' All selected by default
    Next i

    Dim selectedIndices As Variant
    If Not Infra_Interaction.PromptMultiOption( _
        "Select sheets to " & LCase$(selectedMode) & " into current workbook:", _
        "Add Sheet - Select Sheets", _
        sheetNames, _
        defaultChecked, _
        selectedIndices, _
        "AddSheetSelection") Then
        sourceWB.Close SaveChanges:=False
        GoTo CleanExit
    End If

    Dim selCount As Long
    On Error Resume Next
    selCount = UBound(selectedIndices) - LBound(selectedIndices) + 1
    On Error GoTo ErrHandler

    If selCount <= 0 Then
        Infra_Interaction.ShowWarning "No sheets were selected to add.", "Add Sheet"
        sourceWB.Close SaveChanges:=False
        GoTo CleanExit
    End If

    ' --- Step 5: Transfer Selected Sheets ---
    Dim isAllSheetsSelected As Boolean
    isAllSheetsSelected = (selCount = sheetCount)

    Dim activeSheet As Worksheet
    Set activeSheet = targetWB.ActiveSheet

    Dim currentTargetSheet As Worksheet
    Set currentTargetSheet = activeSheet

    Dim idx As Variant
    For Each idx In selectedIndices
        Dim sheetName As String
        sheetName = sheetNames(CLng(idx))

        Dim wsSource As Worksheet
        Set wsSource = sourceWB.Worksheets(sheetName)

        wsSource.Copy After:=currentTargetSheet
        Set currentTargetSheet = targetWB.Worksheets(currentTargetSheet.Index + 1)
    Next idx

    ' --- Step 6: Finalize Source Workbook & File Cleanup ---
    If UCase$(Trim$(selectedMode)) = "CUT" Then
        If isAllSheetsSelected Then
            sourceWB.Close SaveChanges:=False
            If Infra_AppState.FileExists(sourceFilePath) Then
                On Error Resume Next
                Kill sourceFilePath
                On Error GoTo ErrHandler
            End If
        Else
            Application.DisplayAlerts = False
            For Each idx In selectedIndices
                sheetName = sheetNames(CLng(idx))
                On Error Resume Next
                sourceWB.Worksheets(sheetName).Delete
                On Error GoTo ErrHandler
            Next idx
            Application.DisplayAlerts = True
            sourceWB.Save
            sourceWB.Close SaveChanges:=True
        End If
    Else
        sourceWB.Close SaveChanges:=False
    End If

    Infra_Interaction.ShowInfo "Successfully " & LCase$(selectedMode) & "d " & selCount & " sheet(s) into active workbook.", "Add Sheet"

CleanExit:
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not sourceWB Is Nothing Then sourceWB.Close SaveChanges:=False
    On Error GoTo 0
    Infra_Error.HandleError "AddSheet.Execute", Err
    Resume CleanExit
End Sub
