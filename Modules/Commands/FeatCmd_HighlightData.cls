VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FeatCmd_HighlightData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements ICommand
Implements IBatchProcessor

' @Module: FeatCmd_HighlightData
' @Category: Feature
' @Description: Advanced data highlighting tools (Inconsistent Formulas, Duplicates).
' @ManagedBy: BeaverAddin Agent
' @Dependencies: AppContainer, ICommand, ActionContext, HighlightDataRequest, Infra_Error, Infra_Undo, Infra_Progress, Infra_Interaction, Infra_AppStateGuard, Infra_CommandSupport

Private m_CurrentRequest As HighlightDataRequest

Private Property Get ICommand_ExecutionPolicy() As CommandExecutionPolicy
    Set ICommand_ExecutionPolicy = Infra_CommandSupport.PolicyInteractiveUI()
End Property

Private Function ICommand_Validate(ByVal context As ICommandContext) As CommandValidationResult
    Set ICommand_Validate = Infra_CommandSupport.ValidateHasWorksheet(context)
End Function

Private Sub ICommand_Execute(ByVal context As ICommandContext)
    Dim tracker As Object: Set tracker = Infra_Error.Track("HighlightData.Execute")
    On Error GoTo ErrHandler
    
    Dim ctx As ActionContext
    Dim request As HighlightDataRequest
    Dim stateInfo As Collection

    Set stateInfo = Infra_Error.NewStateInfo()

    Set ctx = Infra_CommandSupport.ActionContextFromCommandContext(context)
    If ctx Is Nothing Then GoTo CleanExit
    If ctx.WorksheetRef Is Nothing Or ctx.WorkbookRef Is Nothing Then GoTo CleanExit
    
    If context.CommandName = "ClearHighlights" Then
        ClearWorkbookHighlights ctx.WorkbookRef
        Infra_Interaction.ShowInfo "Done! Cleared all highlights in the workbook.", "Clear Highlights"
        GoTo CleanExit
    End If
    
    Infra_Error.AddState stateInfo, "Workbook", ctx.WorkbookRef.Name
    Infra_Error.AddState stateInfo, "Worksheet", ctx.WorksheetRef.Name
    If ctx.HasRangeSelection And Not ctx.SelectionRange Is Nothing Then
        Infra_Error.AddState stateInfo, "Selection", ctx.SelectionRange.Address(False, False)
    End If

    Dim uiFactory As Object
    Set uiFactory = AppContainer.Resolve("IUIFactory")
    If uiFactory Is Nothing Then GoTo CleanExit

    Set request = uiFactory.ShowHighlightDataDialog(ctx, context.CommandName)
    If request Is Nothing Then GoTo CleanExit
    
    ExecuteHighlightData request

CleanExit:
    Exit Sub

ErrHandler:
    Infra_Error.HandleError "HighlightData.Execute", Err, stateInfo
    Resume CleanExit
End Sub

Private Sub ExecuteHighlightData(ByVal request As HighlightDataRequest)
    Dim tracker As Object: Set tracker = Infra_Error.Track("ExecuteHighlightData")
    On Error GoTo ErrHandler
    
    If request Is Nothing Then GoTo CleanExit
    If request.Context Is Nothing Then GoTo CleanExit
    
    ' Always clear existing highlights in the workbook first
    ClearWorkbookHighlights request.Context.WorkbookRef
    
    Set m_CurrentRequest = request
    
    Dim totalProcessed As Long
    totalProcessed = Infra_BatchProcessor.Execute(request.Context, request.Scope, Me, "Highlight Data", False)
    
    Dim scopeLabel As String
    Select Case request.Scope
        Case TargetScopeSelection: scopeLabel = "selection"
        Case TargetScopeActiveSheet: scopeLabel = "active sheet"
        Case TargetScopeWorkbook: scopeLabel = "workbook"
    End Select
    
    Dim msg As String
    msg = "Done! Highlighted patterns and duplicates in the " & scopeLabel & "."
    Infra_Interaction.ShowInfo msg, "Highlight Data"

CleanExit:
    Set m_CurrentRequest = Nothing
    Exit Sub

ErrHandler:
    Set m_CurrentRequest = Nothing
    Infra_Error.HandleError "ExecuteHighlightData", Err
    Resume CleanExit
End Sub

Private Function IBatchProcessor_ProcessRange(ByVal targetRange As Range) As Long
    ProcessRangeForHighlight targetRange, m_CurrentRequest
    IBatchProcessor_ProcessRange = 0
End Function

Private Function IBatchProcessor_ProcessWorksheet(ByVal ws As Worksheet) As Long
    IBatchProcessor_ProcessWorksheet = 0
End Function

Private Sub ProcessRangeForHighlight(ByRef targetRange As Range, ByVal request As HighlightDataRequest)
    If targetRange Is Nothing Then Exit Sub
    
    Dim ws As Worksheet
    Set ws = targetRange.Worksheet
    
    ' Intersect with UsedRange if targetRange is large to prevent scanning millions of empty cells
    Set targetRange = Infra_CommandSupport.GetSafeProcessingRange(targetRange, 100000, False)
    If targetRange Is Nothing Then Exit Sub
    
    Dim area As Range
    Dim totalAreas As Long
    Dim i As Long

    totalAreas = targetRange.Areas.Count
    For i = 1 To totalAreas
        Set area = targetRange.Areas(i)
        
        ' 1. Highlight Inconsistent Formulas
        If request.HighlightInconsistentFormulas Then
            HighlightInconsistentFormulasInArea area
        End If
        
        ' 2. Highlight Duplicates
        If request.HighlightDuplicates Then
            HighlightDuplicatesInArea area
        End If
        
        ' 3. Highlight Errors
        If request.HighlightErrors Then
            HighlightErrorsInArea area
        End If
        
        ' 4. Highlight Hardcoded Values
        If request.HighlightHardcodedValues Then
            HighlightHardcodedValuesInArea area
        End If
        
        ' 5. Highlight Data Validations
        If request.HighlightDataValidations Then
            HighlightDataValidationsInArea area
        End If
        
        ' 6. Highlight Conditional Formatting
        If request.HighlightConditionalFormatting Then
            HighlightConditionalFormattingInArea area
        End If
        
        ' 7. Highlight Named Ranges
        If request.HighlightNamedRanges Then
            HighlightNamedRangesInArea area
        End If
        
        If Not Infra_Progress.YieldIfDue() Then Exit For
    Next i
End Sub

Private Sub HighlightInconsistentFormulasInArea(ByVal area As Range)
    Dim formulaCells As Range
    If area.CountLarge = 1 Then
        If area.HasFormula Then
            Set formulaCells = area
        End If
    Else
        On Error Resume Next
        Set formulaCells = area.SpecialCells(xlCellTypeFormulas)
        On Error GoTo 0
    End If
    
    If formulaCells Is Nothing Then Exit Sub
    
    ' Enforce MaxFormulaCheckCells safety threshold
    Dim maxCells As Long
    maxCells = Infra_Config.MAX_FORMULA_CHECK_CELLS
    If formulaCells.Cells.CountLarge > maxCells Then
        Dim msg As String
        msg = "The number of formula cells in the area (" & formulaCells.Cells.CountLarge & _
              ") exceeds the safety limit of " & maxCells & " cells. " & _
              "Inconsistent formula checking was skipped to avoid freezing Excel."
        Infra_Interaction.ShowWarning msg, "Highlight Data"
        Exit Sub
    End If
    
    Dim cell As Range
    Dim unionRange As Range
    
    Dim addrList As String
    Dim cellAddr As String
    Dim flushed As Boolean
    Dim flushCount As Long
    
    Dim checkedCount As Long
    On Error Resume Next
    For Each cell In formulaCells.Cells
        checkedCount = checkedCount + 1
        If checkedCount Mod 250 = 0 Then
            If Not Infra_Progress.YieldIfDue() Then Exit For
        End If
        Dim isInc As Boolean
        isInc = False
        isInc = cell.Errors(xlInconsistentFormula).Value
        If Err.Number <> 0 Then
            isInc = False
            Err.Clear
        End If
        
        If isInc Then
            cellAddr = Infra_CommandSupport.GetA1Address(cell.Row, cell.Column)
            Set unionRange = Infra_CommandSupport.AccumulateUnion(unionRange, area.Parent, addrList, cellAddr, False, flushed)
            
            If flushed Then
                flushCount = flushCount + 1
                If flushCount >= 15 And Not unionRange Is Nothing Then
                    unionRange.Interior.Color = Infra_Config.HIGHLIGHT_COLOR
                    Set unionRange = Nothing
                    flushCount = 0
                End If
            End If
        End If
    Next cell
    On Error GoTo 0
    
    Set unionRange = Infra_CommandSupport.AccumulateUnion(unionRange, area.Parent, addrList, "", True)
    If Not unionRange Is Nothing Then
        unionRange.Interior.Color = Infra_Config.HIGHLIGHT_COLOR
    End If
End Sub

Private Sub HighlightDuplicatesInArea(ByVal area As Range)
    If area.Cells.CountLarge <= 1 Then Exit Sub
    
    Dim dataArr As Variant
    dataArr = area.Value2
    
    If IsEmpty(dataArr) Then Exit Sub
    
    Dim valCount As Object
    Set valCount = CreateObject("Scripting.Dictionary")
    valCount.CompareMode = 1 ' Case-insensitive comparison
    
    Dim r As Long, c As Long
    Dim val As Variant
    Dim key As String
    
    ' First pass: count occurrences
    For r = 1 To UBound(dataArr, 1)
        For c = 1 To UBound(dataArr, 2)
            val = dataArr(r, c)
            If Not IsEmpty(val) And Not IsError(val) Then
                key = Trim$(CStr(val))
                If key <> "" Then
                    If valCount.Exists(key) Then
                        valCount(key) = valCount(key) + 1
                    Else
                        valCount(key) = 1
                    End If
                End If
            End If
        Next c
    Next r
    
    ' Second pass: highlight cells with count > 1
    Dim unionRange As Range
    Dim addrList As String
    Dim cellAddr As String
    Dim flushed As Boolean
    Dim flushCount As Long
    
    Dim startRow As Long, startCol As Long
    startRow = area.Row
    startCol = area.Column
    
    For r = 1 To UBound(dataArr, 1)
        For c = 1 To UBound(dataArr, 2)
            val = dataArr(r, c)
            If Not IsEmpty(val) And Not IsError(val) Then
                key = Trim$(CStr(val))
                If key <> "" Then
                    If valCount(key) > 1 Then
                        cellAddr = Infra_CommandSupport.GetA1Address(startRow + r - 1, startCol + c - 1)
                        Set unionRange = Infra_CommandSupport.AccumulateUnion(unionRange, area.Parent, addrList, cellAddr, False, flushed)
                        
                        If flushed Then
                            flushCount = flushCount + 1
                            If flushCount >= 15 And Not unionRange Is Nothing Then
                                unionRange.Interior.Color = Infra_Config.HIGHLIGHT_COLOR
                                Set unionRange = Nothing
                                flushCount = 0
                            End If
                        End If
                    End If
                End If
            End If
        Next c
    Next r
    
    Set unionRange = Infra_CommandSupport.AccumulateUnion(unionRange, area.Parent, addrList, "", True)
    If Not unionRange Is Nothing Then
        unionRange.Interior.Color = Infra_Config.HIGHLIGHT_COLOR
    End If
End Sub

Private Sub HighlightErrorsInArea(ByVal area As Range)
    Dim formulaErrors As Range
    Dim constantErrors As Range
    Dim errorCells As Range
    
    If area.CountLarge = 1 Then
        If IsError(area.Value) Then
            Set errorCells = area
        End If
    Else
        On Error Resume Next
        Set formulaErrors = area.SpecialCells(xlCellTypeFormulas, xlErrors)
        Set constantErrors = area.SpecialCells(xlCellTypeConstants, xlErrors)
        On Error GoTo 0
        
        If Not formulaErrors Is Nothing And Not constantErrors Is Nothing Then
            Set errorCells = Application.Union(formulaErrors, constantErrors)
        ElseIf Not formulaErrors Is Nothing Then
            Set errorCells = formulaErrors
        ElseIf Not constantErrors Is Nothing Then
            Set errorCells = constantErrors
        End If
    End If
    
    If errorCells Is Nothing Then Exit Sub
    
    On Error Resume Next
    errorCells.Interior.Color = Infra_Config.HIGHLIGHT_COLOR
    On Error GoTo 0
End Sub

Private Sub HighlightHardcodedValuesInArea(ByVal area As Range)
    Dim formulaCells As Range
    If area.CountLarge = 1 Then
        If area.HasFormula Then
            Set formulaCells = area
        End If
    Else
        On Error Resume Next
        Set formulaCells = area.SpecialCells(xlCellTypeFormulas)
        On Error GoTo 0
    End If
    
    If formulaCells Is Nothing Then Exit Sub
    
    ' Enforce MaxFormulaCheckCells safety threshold
    Dim maxCells As Long
    maxCells = Infra_Config.MAX_FORMULA_CHECK_CELLS
    If formulaCells.Cells.CountLarge > maxCells Then
        Dim msg As String
        msg = "The number of formula cells in the area (" & formulaCells.Cells.CountLarge & _
              ") exceeds the safety limit of " & maxCells & " cells. " & _
              "Hardcoded value checking was skipped to avoid freezing Excel."
        Infra_Interaction.ShowWarning msg, "Highlight Data"
        Exit Sub
    End If
    
    Dim unionRange As Range
    Dim subArea As Range
    Dim addrList As String
    Dim cellAddr As String
    Dim flushed As Boolean
    Dim flushCount As Long
    
    For Each subArea In formulaCells.Areas
        Dim formulaArr As Variant
        Dim isArray As Boolean
        
        If subArea.Cells.CountLarge = 1 Then
            formulaArr = subArea.Formula2
            isArray = False
        Else
            formulaArr = subArea.Formula2
            isArray = True
        End If
        
        If isArray Then
            Dim r As Long, c As Long
            Dim startRow As Long, startCol As Long
            startRow = subArea.Row
            startCol = subArea.Column
            
            For r = 1 To UBound(formulaArr, 1)
                For c = 1 To UBound(formulaArr, 2)
                    Dim hasHardcoded As Boolean
                    hasHardcoded = False
                    On Error Resume Next
                    hasHardcoded = HasHardcodedValue(CStr(formulaArr(r, c)))
                    On Error GoTo 0
                    
                    If hasHardcoded Then
                        cellAddr = Infra_CommandSupport.GetA1Address(startRow + r - 1, startCol + c - 1)
                        Set unionRange = Infra_CommandSupport.AccumulateUnion(unionRange, area.Parent, addrList, cellAddr, False, flushed)
                        
                        If flushed Then
                            flushCount = flushCount + 1
                            If flushCount >= 15 And Not unionRange Is Nothing Then
                                unionRange.Interior.Color = Infra_Config.HIGHLIGHT_COLOR
                                Set unionRange = Nothing
                                flushCount = 0
                            End If
                        End If
                    End If
                Next c
            Next r
        Else
            Dim singleHasHardcoded As Boolean
            singleHasHardcoded = False
            On Error Resume Next
            singleHasHardcoded = HasHardcodedValue(CStr(formulaArr))
            On Error GoTo 0
            
            If singleHasHardcoded Then
                cellAddr = Infra_CommandSupport.GetA1Address(subArea.Row, subArea.Column)
                Set unionRange = Infra_CommandSupport.AccumulateUnion(unionRange, area.Parent, addrList, cellAddr, False, flushed)
                
                If flushed Then
                    flushCount = flushCount + 1
                    If flushCount >= 15 And Not unionRange Is Nothing Then
                        unionRange.Interior.Color = Infra_Config.HIGHLIGHT_COLOR
                        Set unionRange = Nothing
                        flushCount = 0
                    End If
                End If
            End If
        End If
    Next subArea
    
    Set unionRange = Infra_CommandSupport.AccumulateUnion(unionRange, area.Parent, addrList, "", True)
    If Not unionRange Is Nothing Then
        unionRange.Interior.Color = Infra_Config.HIGHLIGHT_COLOR
    End If
End Sub

Public Function HasHardcodedValue(ByVal formula As String, Optional ByVal rePassed As Object = Nothing) As Boolean
    ' [Bypass Lint] PushContext "HasHardcodedValue" / PopContext / Infra_Error.Track (exempt for CPU performance)
    On Error GoTo ErrHandler

    ' Remove any leading "=" sign
    If Left$(formula, 1) = "=" Then formula = Mid$(formula, 2)
    
    ' Fast native check: if no digits and no quotes, it cannot have hardcoded numbers or strings
    If Not (formula Like "*[0-9]*" Or formula Like "*""*") Then
        HasHardcodedValue = False
        Exit Function
    End If
    
    Static reTextLiteral As Object
    Static reStringLiteral As Object
    Static reTableCol As Object
    Static reSheetRef As Object
    Static reCellRef As Object
    Static reColRef As Object
    Static reRowRef As Object
    Static reNumber As Object
    Static initialized As Boolean

    If Not initialized Then
        Set reTextLiteral = CreateObject("VBScript.RegExp")
        reTextLiteral.Global = True
        reTextLiteral.IgnoreCase = True
        reTextLiteral.Pattern = """([^""]+)"""

        Set reStringLiteral = CreateObject("VBScript.RegExp")
        reStringLiteral.Global = True
        reStringLiteral.IgnoreCase = True
        reStringLiteral.Pattern = """[^""]*"""

        Set reTableCol = CreateObject("VBScript.RegExp")
        reTableCol.Global = True
        reTableCol.IgnoreCase = True
        reTableCol.Pattern = "\[[^\]]*\]"

        Set reSheetRef = CreateObject("VBScript.RegExp")
        reSheetRef.Global = True
        reSheetRef.IgnoreCase = True
        reSheetRef.Pattern = "'[^']*'!|[A-Za-z0-9_\.]+!"

        Set reCellRef = CreateObject("VBScript.RegExp")
        reCellRef.Global = True
        reCellRef.IgnoreCase = True
        reCellRef.Pattern = "\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?"

        Set reColRef = CreateObject("VBScript.RegExp")
        reColRef.Global = True
        reColRef.IgnoreCase = True
        reColRef.Pattern = "\$?[A-Z]{1,3}:\$?[A-Z]{1,3}"

        Set reRowRef = CreateObject("VBScript.RegExp")
        reRowRef.Global = True
        reRowRef.IgnoreCase = True
        reRowRef.Pattern = "\$?\d+:\$?\d+"

        Set reNumber = CreateObject("VBScript.RegExp")
        reNumber.Global = True
        reNumber.IgnoreCase = True
        reNumber.Pattern = "\b\d+(?:\.\d+)?(?:[eE][+-]?\d+)?\b"

        initialized = True
    End If

    ' 1. Check for non-empty text literals only if formula contains quotes
    If InStr(1, formula, """", vbBinaryCompare) > 0 Then
        If reTextLiteral.Test(formula) Then
            HasHardcodedValue = True
            GoTo CleanExit
        End If
        formula = reStringLiteral.Replace(formula, "")
    End If
    
    ' 2. Strip table column/field references only if formula contains "["
    If InStr(1, formula, "[", vbBinaryCompare) > 0 Then
        formula = reTableCol.Replace(formula, "")
    End If
    
    ' 3. Strip sheet references only if formula contains "!"
    If InStr(1, formula, "!", vbBinaryCompare) > 0 Then
        formula = reSheetRef.Replace(formula, "")
    End If
    
    ' 4. Strip standard cell/range references
    formula = reCellRef.Replace(formula, "")
    If InStr(1, formula, ":", vbBinaryCompare) > 0 Then
        formula = reColRef.Replace(formula, "")
        formula = reRowRef.Replace(formula, "")
    End If
    
    ' 5. Look for standalone numbers.
    ' Word boundary \b ensures it's a standalone token.
    Dim matches As Object
    Set matches = reNumber.Execute(formula)
    If matches.Count > 0 Then
        ' Exclude 0 and 1 as they are common offsets/flags in MATCH, LEFT, VLOOKUP, etc.
        Dim match As Object
        For Each match In matches
            Dim val As String
            val = match.Value
            If val <> "0" And val <> "1" Then
                HasHardcodedValue = True
                GoTo CleanExit
            End If
        Next match
    End If
    
    HasHardcodedValue = False

CleanExit:
    Exit Function

ErrHandler:
    Infra_Error.HandleError "HasHardcodedValue", Err
    Resume CleanExit
End Function

Private Sub HighlightDataValidationsInArea(ByVal area As Range)
    Dim validationCells As Range
    If area.CountLarge = 1 Then
        Dim hasVal As Boolean
        hasVal = False
        On Error Resume Next
        Dim valType As Long
        valType = area.Validation.Type
        If Err.Number = 0 Then hasVal = True
        On Error GoTo 0
        If hasVal Then Set validationCells = area
    Else
        On Error Resume Next
        Set validationCells = area.SpecialCells(xlCellTypeAllValidation)
        On Error GoTo 0
    End If
    
    If validationCells Is Nothing Then Exit Sub
    
    On Error Resume Next
    validationCells.Interior.Color = Infra_Config.HIGHLIGHT_COLOR
    On Error GoTo 0
End Sub

Private Sub HighlightConditionalFormattingInArea(ByVal area As Range)
    Dim cfCells As Range
    If area.CountLarge = 1 Then
        If area.FormatConditions.Count > 0 Then Set cfCells = area
    Else
        On Error Resume Next
        Set cfCells = area.SpecialCells(xlCellTypeAllFormatConditions)
        On Error GoTo 0
    End If
    
    If cfCells Is Nothing Then Exit Sub
    
    On Error Resume Next
    cfCells.Interior.Color = Infra_Config.HIGHLIGHT_COLOR
    On Error GoTo 0
End Sub

Private Sub HighlightNamedRangesInArea(ByVal area As Range)
    Dim tracker As Object: Set tracker = Infra_Error.Track("HighlightNamedRangesInArea")
    On Error GoTo ErrHandler

    Dim ws As Worksheet: Set ws = area.Worksheet
    Dim wb As Workbook: Set wb = ws.Parent
    Dim unionRange As Range
    Dim addrList As String
    Dim flushCount As Long

    CollectMatchingNamedRanges wb.Names, ws, area, unionRange, addrList, flushCount
    CollectMatchingNamedRanges ws.Names, ws, area, unionRange, addrList, flushCount

    Set unionRange = Infra_CommandSupport.AccumulateUnion(unionRange, ws, addrList, vbNullString, True)
    If Not unionRange Is Nothing Then
        unionRange.Interior.Color = Infra_Config.HIGHLIGHT_NAMED_RANGES_COLOR
    End If

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "HighlightNamedRangesInArea", Err
    Resume CleanExit
End Sub

Private Sub CollectMatchingNamedRanges( _
    ByVal namesCollection As Names, _
    ByVal ws As Worksheet, _
    ByVal area As Range, _
    ByRef unionRange As Range, _
    ByRef addrList As String, _
    ByRef flushCount As Long)

    Dim nameObj As Name
    Dim refersToFormula As String
    Dim sheetName As String
    Dim rangeAddress As String
    Dim refersRange As Range
    Dim intersectRange As Range
    Dim flushed As Boolean

    For Each nameObj In namesCollection
        refersToFormula = vbNullString
        On Error Resume Next
        refersToFormula = nameObj.RefersTo
        On Error GoTo 0

        If Infra_CommandSupport.ParseSimpleRefersTo(refersToFormula, sheetName, rangeAddress) Then
            If StrComp(sheetName, ws.Name, vbTextCompare) = 0 Then
                Set refersRange = Nothing
                On Error Resume Next
                Set refersRange = ws.Range(rangeAddress)
                On Error GoTo 0

                If Not refersRange Is Nothing Then
                    Set intersectRange = Application.Intersect(refersRange, area)
                    If Not intersectRange Is Nothing Then
                        Set unionRange = Infra_CommandSupport.AccumulateUnion(unionRange, ws, addrList, intersectRange.Address(False, False), False, flushed)
                        If flushed Then
                            flushCount = flushCount + 1
                            If flushCount >= 15 And Not unionRange Is Nothing Then
                                unionRange.Interior.Color = Infra_Config.HIGHLIGHT_NAMED_RANGES_COLOR
                                Set unionRange = Nothing
                                flushCount = 0
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next nameObj
End Sub

' --- Testing Entry Points ---
Public Sub HighlightRangeDirect(ByVal targetRange As Range)
    Dim tracker As Object: Set tracker = Infra_Error.Track("HighlightRangeDirect")
    On Error GoTo ErrHandler
    
    Dim request As New HighlightDataRequest
    ProcessRangeForHighlight targetRange, request

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "HighlightRangeDirect", Err
    Resume CleanExit
End Sub

Public Sub HighlightRangeWithOptionsDirect(ByVal targetRange As Range, ByVal request As HighlightDataRequest)
    Dim tracker As Object: Set tracker = Infra_Error.Track("HighlightRangeWithOptionsDirect")
    On Error GoTo ErrHandler
    
    ProcessRangeForHighlight targetRange, request

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "HighlightRangeWithOptionsDirect", Err
    Resume CleanExit
End Sub

Public Sub ClearWorkbookHighlights(ByVal wb As Workbook)
    Dim tracker As Object: Set tracker = Infra_Error.Track("ClearWorkbookHighlights")
    Dim guard As New Infra_AppStateGuard
    On Error GoTo ErrHandler

    Dim targetColor As Long
    targetColor = Infra_Config.HIGHLIGHT_COLOR
    
    Dim targetBlueColor As Long
    targetBlueColor = Infra_Config.HIGHLIGHT_NAMED_RANGES_COLOR
    
    ' Configure app state to optimize replacement performance
    guard.ApplySilent

    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If Left$(ws.Name, 1) <> "_" Then
            guard.TrackWorksheet ws

            Dim ur As Range
            Set ur = ws.UsedRange

            ' Fast short-circuit: if UsedRange has a uniform interior color, handle directly without SearchFormat Replace
            Dim bgColorIdx As Variant
            bgColorIdx = Null
            On Error Resume Next
            bgColorIdx = ur.Interior.ColorIndex
            On Error GoTo ErrHandler
            If Not IsNull(bgColorIdx) Then
                If bgColorIdx = xlColorIndexNone Then
                    GoTo NextSheet
                Else
                    Dim uniformColor As Variant
                    uniformColor = Null
                    On Error Resume Next
                    uniformColor = ur.Interior.Color
                    On Error GoTo ErrHandler
                    If Not IsNull(uniformColor) Then
                        If CLng(uniformColor) = targetColor Or CLng(uniformColor) = targetBlueColor Then
                            ur.Interior.ColorIndex = xlColorIndexNone
                        End If
                        GoTo NextSheet
                    End If
                End If
            End If

            ' Clear targetColor
            Application.FindFormat.Clear
            Application.FindFormat.Interior.Color = targetColor
            Application.ReplaceFormat.Clear
            Application.ReplaceFormat.Interior.ColorIndex = xlNone
            
            On Error Resume Next
            ur.Replace What:="", Replacement:="", LookAt:=xlPart, SearchOrder:=xlByRows, MatchCase:=False, SearchFormat:=True, ReplaceFormat:=True
            On Error GoTo ErrHandler
            
            ' Clear targetBlueColor
            Application.FindFormat.Clear
            Application.FindFormat.Interior.Color = targetBlueColor
            Application.ReplaceFormat.Clear
            Application.ReplaceFormat.Interior.ColorIndex = xlNone
            
            On Error Resume Next
            ur.Replace What:="", Replacement:="", LookAt:=xlPart, SearchOrder:=xlByRows, MatchCase:=False, SearchFormat:=True, ReplaceFormat:=True
            On Error GoTo ErrHandler
        End If
NextSheet:
    Next ws

CleanExit:
    On Error Resume Next
    Application.FindFormat.Clear
    Application.ReplaceFormat.Clear
    On Error GoTo 0
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "ClearWorkbookHighlights", Err
    Resume CleanExit
End Sub
