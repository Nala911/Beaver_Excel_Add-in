VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FeatCmd_ModelExplorer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements ICommand

' @Module: FeatCmd_ModelExplorer
' @Category: Feature
' @Description: Opens the floating Model Explorer tree to trace cell precedents to their roots and downstream dependents across the workbook.
' @ManagedBy: BeaverAddin Agent
' @Dependencies: ICommand, ICommandContext, ActionContext, CommandExecutionPolicy, CommandValidationResult, AppContainer, Infra_CommandSupport, Infra_Error

Private Property Get ICommand_ExecutionPolicy() As CommandExecutionPolicy
    Set ICommand_ExecutionPolicy = Infra_CommandSupport.PolicyInteractiveUI()
End Property

Private Function ICommand_Validate(ByVal context As ICommandContext) As CommandValidationResult
    Set ICommand_Validate = Infra_CommandSupport.ValidateHasWorksheet(context)
End Function

Private Sub ICommand_Execute(ByVal context As ICommandContext)
    Dim tracker As Object: Set tracker = Infra_Error.Track("ModelExplorer.Execute")
    On Error GoTo ErrHandler

    Dim ctx As ActionContext
    Set ctx = Infra_CommandSupport.ActionContextFromCommandContext(context)
    If ctx Is Nothing Then GoTo CleanExit
    If ctx.WorkbookRef Is Nothing Or ctx.WorksheetRef Is Nothing Then GoTo CleanExit

    Dim uiFactory As Object
    Set uiFactory = AppContainer.Resolve("IUIFactory")
    If uiFactory Is Nothing Then GoTo CleanExit

    uiFactory.ShowModelExplorerDialog ctx

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "ModelExplorer.Execute", Err
    Resume CleanExit
End Sub
