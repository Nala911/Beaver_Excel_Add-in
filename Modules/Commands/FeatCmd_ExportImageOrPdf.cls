VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FeatCmd_ExportImageOrPdf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements ICommand

' @Module: FeatCmd_ExportImageOrPdf
' @Category: Feature
' @Description: Exports selected range as a PNG image or high-quality PDF.
' @ManagedBy: BeaverAddin Agent
' @Dependencies: AppContainer, Infra_PageSetupBackup, Infra_AppStateGuard

Private Property Get ICommand_ExecutionPolicy() As CommandExecutionPolicy
    Set ICommand_ExecutionPolicy = Infra_CommandSupport.PolicyInteractiveUI()
End Property

Private Function ICommand_Validate(ByVal context As ICommandContext) As CommandValidationResult
    Set ICommand_Validate = Infra_CommandSupport.ValidateHasWorksheet(context)
End Function

Private Sub ICommand_Execute(ByVal context As ICommandContext)
    Dim tracker As Object: Set tracker = Infra_Error.Track("Export.Execute")
    On Error GoTo ErrHandler

    Dim ctx As ActionContext
    Dim stateInfo As Collection
    Set stateInfo = Infra_Error.NewStateInfo()
    
    Set ctx = Infra_CommandSupport.ActionContextFromCommandContext(context)
    If ctx Is Nothing Then GoTo CleanExit
    If ctx.WorksheetRef Is Nothing Then GoTo CleanExit
    Infra_Error.AddState stateInfo, "Worksheet", ctx.WorksheetRef.Name

    Dim ws As Worksheet
    Set ws = ctx.WorksheetRef

    Dim uiFactory As Object
    Set uiFactory = AppContainer.Resolve("IUIFactory")
    If uiFactory Is Nothing Then GoTo CleanExit

    Dim request As ExportRequest
    Set request = uiFactory.ShowExportDialog(ctx, context.CommandName)
    If request Is Nothing Then GoTo CleanExit
    If request.SourceRange Is Nothing Then GoTo CleanExit

    If request.CopyToClipboard Then
        Application.StatusBar = "Beaver: Copying content to clipboard..."
        request.SourceRange.CopyPicture Appearance:=xlScreen, Format:=xlPicture
        Infra_Interaction.ShowInfo "Content copied to clipboard! You can now paste (Ctrl+V) directly into Gmail, WhatsApp, or any application.", Infra_Config.ADDIN_NAME & " - Copy to Clipboard"
        GoTo CleanExit
    End If

    If request.OutputPath = vbNullString Then GoTo CleanExit

    If request.ExportAsPng Then
        Application.StatusBar = "Beaver: Exporting image - please wait..."
        If Not ExportAsPngImpl(request.SourceRange, request.ScaleFactor, request.OutputPath) Then GoTo CleanExit
        Infra_Interaction.ShowInfo "Export saved:" & vbCrLf & request.OutputPath, Infra_Config.ADDIN_NAME & " - Export"
    Else
        Application.StatusBar = "Beaver: Exporting PDF - please wait..."
        Dim success As Boolean
        success = False

        If request.ExportScope = "Workbook" Then
            success = ExportWorkbookPdf(ws.Parent, request.OutputPath)
        ElseIf request.ExportScope = "Sheet" Then
            success = ExportSheetPdf(ws, request.OutputPath)
        Else
            success = ExportRangesPdf(ws, request.SourceRange, request.OutputPath)
        End If

        If success Then
            Infra_Interaction.ShowInfo "PDF exported successfully:" & vbCrLf & request.OutputPath, Infra_Config.ADDIN_NAME & " - Export PDF"
        End If
    End If

CleanExit:
    Application.StatusBar = False
    Exit Sub

ErrHandler:
    Application.StatusBar = False
    Infra_Error.HandleError "Export.Execute", Err, stateInfo
    Resume CleanExit
End Sub

Private Function ExportAsPngImpl(ByVal selRng As Range, ByVal scaleFactor As Long, ByVal filePath As String) As Boolean
    Dim tracker As Object: Set tracker = Infra_Error.Track("ExportAsPngImpl")
    On Error GoTo ErrHandler
    
    Dim srcWS As Worksheet
    Dim tmpWS As Worksheet
    Dim chtObj As ChartObject
    Dim userWB As Workbook

    If selRng Is Nothing Then GoTo CleanExit

    Set srcWS = selRng.Worksheet
    ' Copy range as picture
    On Error Resume Next
    selRng.CopyPicture Appearance:=xlPrinter, Format:=xlPicture
    If Err.Number <> 0 Then
        Err.Clear
        Infra_Interaction.ShowCritical "Failed to copy range as picture."
        On Error GoTo ErrHandler
        GoTo CleanExit
    End If
    On Error GoTo ErrHandler

    ' Temp sheet on the add-in workbook (ThisWorkbook) to preserve user's Undo stack
    Set tmpWS = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    tmpWS.Name = "tmpExport_" & Format(Now, "hhmmss")

    ' Temp chart
    Set chtObj = tmpWS.ChartObjects.Add(10, 10, Application.CentimetersToPoints(2), Application.CentimetersToPoints(2))

    ' Paste and resize
    On Error Resume Next
    chtObj.Activate
    chtObj.Chart.Paste
    If Err.Number <> 0 Then
        Err.Clear
        Infra_Interaction.ShowCritical "Failed to paste picture into chart."
        On Error GoTo ErrHandler
        GoTo PngCleanup
    End If
    On Error GoTo ErrHandler

    With chtObj
        .Width = selRng.Width * scaleFactor
        .Height = selRng.Height * scaleFactor
    End With

    ' Brief yield so chart finishes layout without hardcoded 1-second blocking loop [Allow Raw DoEvents]
    DoEvents

    If Not chtObj.Chart.Export(filePath) Then
        Infra_Interaction.ShowCritical "Export failed. Try a lower scale factor or check Desktop permissions.", _
                                       Infra_Config.ADDIN_NAME & " - Export Error"
        GoTo PngCleanup
    End If

    ExportAsPngImpl = True

PngCleanup:
CleanExit:
    On Error Resume Next
    If Not chtObj Is Nothing Then chtObj.Delete
    If Not tmpWS Is Nothing Then
        Application.DisplayAlerts = False
        tmpWS.Delete
        Application.DisplayAlerts = True
    End If
    Application.CutCopyMode = False
    On Error GoTo 0
    Exit Function

ErrHandler:
    Infra_Error.HandleError "ExportAsPngImpl", Err
    Resume PngCleanup
End Function

Private Sub ApplyStandardPageSetup(ByVal ws As Worksheet, ByVal printAreaAddress As String)
    Dim tracker As Object: Set tracker = Infra_Error.Track("ApplyStandardPageSetup")
    On Error GoTo ErrHandler

    With ws.PageSetup
        .PrintArea = printAreaAddress
        .Orientation = xlLandscape
        .PaperSize = xlPaperA4
        .LeftMargin = Application.InchesToPoints(0.25)
        .RightMargin = Application.InchesToPoints(0.25)
        .TopMargin = Application.InchesToPoints(0.75)
        .BottomMargin = Application.InchesToPoints(0.75)
        .HeaderMargin = Application.InchesToPoints(0.3)
        .FooterMargin = Application.InchesToPoints(0.3)
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterHorizontally = True
        .CenterVertically = False
    End With

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "ApplyStandardPageSetup", Err
    Resume CleanExit
End Sub

Private Function ExportAsPdfImpl(ByVal exportRng As Range, ByVal filePath As String) As Boolean
    Dim tracker As Object: Set tracker = Infra_Error.Track("ExportAsPdfImpl")
    On Error GoTo ErrHandler
    
    Dim ws As Worksheet
    Set ws = exportRng.Worksheet

    Dim guard As New Infra_AppStateGuard
    guard.ApplySilent True
    guard.TrackWorksheet ws

    Dim backupObj As New Infra_PageSetupBackup
    backupObj.Backup ws

    ApplyStandardPageSetup ws, exportRng.Address

    ws.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:=filePath, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=False

    ExportAsPdfImpl = True

CleanExit:
    On Error Resume Next
    backupObj.Restore
    On Error GoTo 0
    Exit Function

ErrHandler:
    Infra_Error.HandleError "ExportAsPdfImpl", Err
    Resume CleanExit
End Function

Private Function ExportRangesPdf(ByVal ws As Worksheet, ByVal selRng As Range, ByVal outputPath As String) As Boolean
    Dim tracker As Object: Set tracker = Infra_Error.Track("ExportRangesPdf")
    Dim guard As New Infra_AppStateGuard
    guard.ApplySilent True
    guard.TrackWorksheet ws
    On Error GoTo ErrHandler

    Dim backupObj As New Infra_PageSetupBackup
    backupObj.Backup ws
    
    ' Intersect selected areas with the used range to prevent massive blank grids
    Dim area As Range
    Dim intersectRange As Range
    Dim printAreaAddress As String
    printAreaAddress = ""
    
    For Each area In selRng.Areas
        Set intersectRange = Intersect(area, ws.UsedRange)
        If Not intersectRange Is Nothing Then
            If printAreaAddress <> "" Then
                printAreaAddress = printAreaAddress & ","
            End If
            printAreaAddress = printAreaAddress & intersectRange.Address
        End If
    Next area
    
    ' Fallback to UsedRange if no areas intersect
    If printAreaAddress = "" Then
        printAreaAddress = ws.UsedRange.Address
    End If
    
    ' Apply standard PDF settings
    ApplyStandardPageSetup ws, printAreaAddress
    
    ws.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:=outputPath, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=False
        
    ExportRangesPdf = True

CleanExit:
    On Error Resume Next
    backupObj.Restore
    On Error GoTo 0
    Exit Function

ErrHandler:
    Infra_Error.HandleError "ExportRangesPdf", Err
    Resume CleanExit
End Function

Private Function ExportSheetPdf(ByVal ws As Worksheet, ByVal outputPath As String) As Boolean
    Dim tracker As Object: Set tracker = Infra_Error.Track("ExportSheetPdf")
    Dim guard As New Infra_AppStateGuard
    guard.ApplySilent True
    guard.TrackWorksheet ws
    On Error GoTo ErrHandler

    Dim backupObj As New Infra_PageSetupBackup
    backupObj.Backup ws
    
    ' Apply standard PDF settings
    ApplyStandardPageSetup ws, ws.UsedRange.Address
    
    ws.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:=outputPath, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=False
        
    ExportSheetPdf = True

CleanExit:
    On Error Resume Next
    backupObj.Restore
    On Error GoTo 0
    Exit Function

ErrHandler:
    Infra_Error.HandleError "ExportSheetPdf", Err
    Resume CleanExit
End Function

Private Function ExportWorkbookPdf(ByVal wb As Workbook, ByVal outputPath As String) As Boolean
    Dim tracker As Object: Set tracker = Infra_Error.Track("ExportWorkbookPdf")
    Dim guard As New Infra_AppStateGuard
    guard.ApplySilent True
    On Error GoTo ErrHandler
    
    Dim backups As New Collection
    Dim ws As Worksheet
    Dim backupObj As Infra_PageSetupBackup
    
    ' First, verify there is at least one visible worksheet with data
    Dim visibleWithDataCount As Long
    visibleWithDataCount = 0
    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible Then
            If Not ws.UsedRange Is Nothing Then
                If Application.WorksheetFunction.CountA(ws.UsedRange) > 0 Then
                    visibleWithDataCount = visibleWithDataCount + 1
                End If
            End If
        End If
    Next ws
    
    If visibleWithDataCount = 0 Then
        Infra_Interaction.ShowWarning "No visible worksheets with data were found in the active workbook.", "Export PDF"
        ExportWorkbookPdf = False
        GoTo CleanExit
    End If
    
    ' Proceed with setting up layout and visibility
    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible Then
            Dim hasData As Boolean
            hasData = False
            If Not ws.UsedRange Is Nothing Then
                If Application.WorksheetFunction.CountA(ws.UsedRange) > 0 Then
                    hasData = True
                End If
            End If
            
            Set backupObj = New Infra_PageSetupBackup
            backupObj.Backup ws
            backups.Add backupObj
            
            If hasData Then
                guard.TrackWorksheet ws
                ' Set up print area and layout on visible sheets with data
                ApplyStandardPageSetup ws, ws.UsedRange.Address
            Else
                ' Temporarily hide empty sheets so they aren't printed
                ws.Visible = xlSheetHidden
            End If
        End If
    Next ws
    
    ' Export the workbook
    wb.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:=outputPath, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=False
        
    ExportWorkbookPdf = True

CleanExit:
    On Error Resume Next
    ' Restore all sheet settings and visibilities in reverse order
    If backups.Count > 0 Then
        Dim i As Long
        For i = backups.Count To 1 Step -1
            Set backupObj = backups.Item(i)
            backupObj.Restore
        Next i
    End If
    On Error GoTo 0
    Exit Function

ErrHandler:
    Infra_Error.HandleError "ExportWorkbookPdf", Err
    Resume CleanExit
End Function
