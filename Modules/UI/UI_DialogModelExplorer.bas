Attribute VB_Name = "UI_DialogModelExplorer"
Option Explicit

' @Module: UI_DialogModelExplorer
' @Category: UI
' @Description: Coordinates launching or re-focusing the floating Model Explorer formula auditor form.
' @ManagedBy: BeaverAddin Agent
' @Dependencies: ActionContext, Infra_Error, UI_ModelExplorer

Public Sub ShowModelExplorerDialog(ByVal ctx As ActionContext)
    Dim tracker As Object: Set tracker = Infra_Error.Track("ShowModelExplorerDialog")
    On Error GoTo ErrHandler

    If ctx Is Nothing Then GoTo CleanExit
    If ctx.WorkbookRef Is Nothing Or ctx.WorksheetRef Is Nothing Then GoTo CleanExit

    Dim targetRng As Range
    If Not ctx.ActiveCellRef Is Nothing Then
        Set targetRng = ctx.ActiveCellRef
    ElseIf Not ctx.SelectionRange Is Nothing Then
        Set targetRng = ctx.SelectionRange
    Else
        Set targetRng = ctx.WorksheetRef.Cells(1, 1)
    End If

    If Not Application.Visible Or Test_Runner.IsRunning Then
        GoTo CleanExit
    End If

    Dim frm As UI_ModelExplorer
    Set frm = FindLoadedExplorerForm()
    If frm Is Nothing Then
        Set frm = New UI_ModelExplorer
        frm.ConfigureExplorer ctx.WorkbookRef, targetRng, "BOTH"
        If frm.Tracer Is Nothing Then
            Unload frm
            GoTo CleanExit
        ElseIf frm.Tracer.CurrentRoot Is Nothing Then
            Unload frm
            GoTo CleanExit
        End If
        frm.Show vbModeless
    Else
        frm.ConfigureExplorer ctx.WorkbookRef, targetRng, frm.CurrentDirection
        If Not frm.Visible Then
            frm.Show vbModeless
        End If
    End If

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "ShowModelExplorerDialog", Err
    Resume CleanExit
End Sub

Private Function FindLoadedExplorerForm() As UI_ModelExplorer
    Dim f As Object
    For Each f In VBA.UserForms
        If TypeName(f) = "UI_ModelExplorer" Then
            Set FindLoadedExplorerForm = f
            Exit Function
        End If
    Next f
End Function
