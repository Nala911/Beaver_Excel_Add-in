VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FeatCmd_SeparateSheet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements ICommand

' @Module: FeatCmd_SeparateSheet
' @Category: Feature
' @Description: Separates worksheets from the active workbook into a new or existing target workbook (Copy or Cut).
' @Dependencies: ActionContext, CommandExecutionPolicy, CommandValidationResult, ICommand, ICommandContext, Infra_AppState, Infra_AppStateGuard, Infra_CommandSupport, Infra_Error, Infra_Interaction

Private Property Get ICommand_ExecutionPolicy() As CommandExecutionPolicy
    Set ICommand_ExecutionPolicy = Infra_CommandSupport.PolicyInteractiveUI()
End Property

Private Function ICommand_Validate(ByVal context As ICommandContext) As CommandValidationResult
    Set ICommand_Validate = Infra_CommandSupport.ValidateHasWorkbook(context)
End Function

Private Sub ICommand_Execute(ByVal context As ICommandContext)
    Dim tracker As Object: Set tracker = Infra_Error.Track("SeparateSheet.Execute")
    On Error GoTo ErrHandler

    Dim ctx As ActionContext
    Set ctx = Infra_CommandSupport.ActionContextFromCommandContext(context)
    If ctx Is Nothing Then GoTo CleanExit

    Dim sourceWB As Workbook
    Set sourceWB = ctx.WorkbookRef
    If sourceWB Is Nothing Then GoTo CleanExit

    ' --- Step 1: Prompt Copy vs Cut Option ---
    Dim modeOptions As Variant
    modeOptions = Array("Copy", "Cut")

    Dim selectedMode As String
    If Not Infra_Interaction.PromptOption( _
        "Do you want to Copy or Cut sheets to a separate workbook?", _
        "Separate Sheet", _
        "Copy", _
        modeOptions, _
        selectedMode, _
        "SeparateSheetMode") Then
        GoTo CleanExit
    End If

    ' --- Step 2: Build Sheet List & Prompt Multi-Option ---
    Dim sheetCount As Long
    sheetCount = sourceWB.Worksheets.Count

    If sheetCount = 0 Then
        Infra_Interaction.ShowWarning "The active workbook contains no worksheets.", "Separate Sheet"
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
        "Select sheets to " & LCase$(selectedMode) & " into separate workbook:", _
        "Separate Sheet - Select Sheets", _
        sheetNames, _
        defaultChecked, _
        selectedIndices, _
        "SeparateSheetSelection") Then
        GoTo CleanExit
    End If

    Dim selCount As Long
    On Error Resume Next
    selCount = UBound(selectedIndices) - LBound(selectedIndices) + 1
    On Error GoTo ErrHandler

    If selCount <= 0 Then
        Infra_Interaction.ShowWarning "No sheets were selected to separate.", "Separate Sheet"
        GoTo CleanExit
    End If

    ' --- Step 3: Prompt Save As / Destination File Selection ---
    Dim defaultFileName As String
    defaultFileName = sourceWB.Name
    Dim dotPos As Long
    dotPos = InStrRev(defaultFileName, ".")
    If dotPos > 0 Then
        defaultFileName = Left(defaultFileName, dotPos - 1)
    End If
    defaultFileName = defaultFileName & "_Separated.xlsx"

    Dim destFilePath As String
    If Not Infra_Interaction.PromptSaveAsPath( _
        "Select Destination Excel File", _
        defaultFileName, _
        "Excel Workbook (*.xlsx), *.xlsx", _
        destFilePath) Then
        GoTo CleanExit
    End If

    If UCase$(Trim$(destFilePath)) = UCase$(Trim$(sourceWB.FullName)) Then
        Infra_Interaction.ShowWarning "Cannot separate sheets into the active workbook itself.", "Separate Sheet"
        GoTo CleanExit
    End If

    ' --- Step 4: Open or Create Destination Workbook ---
    Dim guard As New Infra_AppStateGuard
    guard.ApplySilent
    Dim destWB As Workbook
    Dim isNewDestWb As Boolean
    isNewDestWb = False

    On Error Resume Next
    If Infra_AppState.FileExists(destFilePath) Then
        Set destWB = Workbooks.Open(Filename:=destFilePath, ReadOnly:=False)
    Else
        Set destWB = Workbooks.Add(xlWBATWorksheet)
        isNewDestWb = True
    End If
    On Error GoTo ErrHandler

    If destWB Is Nothing Then
        Infra_Interaction.ShowCritical "Failed to create or open destination Excel file.", "Separate Sheet"
        GoTo CleanExit
    End If

    ' --- Step 5: Transfer Sheets to Destination Workbook ---
    Dim isAllSheetsSelected As Boolean
    isAllSheetsSelected = (selCount = sheetCount)

    Dim initialDestSheetCount As Long
    initialDestSheetCount = destWB.Worksheets.Count

    Dim targetSheet As Worksheet
    Set targetSheet = destWB.Worksheets(initialDestSheetCount)

    Dim idx As Variant
    For Each idx In selectedIndices
        Dim sheetName As String
        sheetName = sheetNames(CLng(idx))

        Dim wsSource As Worksheet
        Set wsSource = sourceWB.Worksheets(sheetName)

        wsSource.Copy After:=targetSheet
        Set targetSheet = destWB.Worksheets(targetSheet.Index + 1)
    Next idx

    ' If destination workbook was newly created, remove the temporary default single sheet
    If isNewDestWb And destWB.Worksheets.Count > selCount Then
        Application.DisplayAlerts = False
        On Error Resume Next
        destWB.Worksheets(1).Delete
        On Error GoTo ErrHandler
        Application.DisplayAlerts = True
    End If

    ' Save and close destination workbook
    Application.DisplayAlerts = False
    destWB.SaveAs Filename:=destFilePath, FileFormat:=xlOpenXMLWorkbook
    Application.DisplayAlerts = True

    ' --- Step 6: Finalize Source Workbook & File Cleanup ---
    If UCase$(Trim$(selectedMode)) = "CUT" Then
        If isAllSheetsSelected Then
            Dim sourceWbName As String
            sourceWbName = sourceWB.Name
            Dim sourceWbPath As String
            sourceWbPath = sourceWB.FullName

            ' Defer closing & deleting source workbook so Ribbon callback completes cleanly
            Application.OnTime EarliestTime:=Now, Procedure:="'Infra_CommandSupport.CloseAndDeleteWorkbookDeferred """ & Replace(sourceWbName, "'", "''") & """, """ & Replace(sourceWbPath, "'", "''") & """'"
            Infra_Interaction.ShowInfo "All sheets were separated into:" & vbCrLf & destFilePath & vbCrLf & vbCrLf & "Original workbook closed and deleted.", "Separate Sheet"
            GoTo CleanExit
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
        End If
    End If

    Infra_Interaction.ShowInfo "Successfully " & LCase$(selectedMode) & "d " & selCount & " sheet(s) to:" & vbCrLf & destFilePath, "Separate Sheet"

CleanExit:
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not destWB Is Nothing Then destWB.Close SaveChanges:=False
    On Error GoTo 0
    Infra_Error.HandleError "SeparateSheet.Execute", Err
    Resume CleanExit
End Sub
