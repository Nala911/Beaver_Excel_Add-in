Attribute VB_Name = "Infra_Undo"
Option Explicit

' @Module: Infra_Undo
' @Category: Infrastructure
' @Description: Custom Undo management for macro-driven changes.
' @ManagedBy: BeaverAddin Agent
' @Dependencies: Infra_Error, Infra_CommandSupport, Infra_AppStateGuard

Private Const UNDO_SHEET_NAME As String = "_BeaverUndo"
Private Const UNDO_META_WORKBOOK_NAME As String = "BeaverUndoWorkbook"
Private Const UNDO_META_WORKSHEET_NAME As String = "BeaverUndoWorksheet"
Private Const UNDO_META_ADDRESS_NAME As String = "BeaverUndoAddress"
Private Const UNDO_META_ACTION_NAME As String = "BeaverUndoAction"
Private Const UNDO_META_CAPTURE_MODE As String = "BeaverUndoCaptureMode"
Private Const MEMORY_UNDO_MAX_CELLS As Long = 250000
Private m_PendingUndoAction As String
Private m_UseMemoryUndo As Boolean
Private m_MemoryValues As Collection
Private m_MemoryFormulas As Collection
Private m_MemoryFormats As Collection
Private m_MemoryHasFormulas As Collection
Private m_MemoryMergeAddresses As Collection
Private m_LastUndoAddress As String
Private m_MemWorkbookName As String
Private m_MemWorksheetName As String
Private m_MemAddress As String
Private m_MemActionName As String
Private m_MemCaptureMode As UndoCaptureMode
Private m_HasWorksheetUndoMetadata As Boolean

' Captures the state of a range and registers an Undo action.
' Call this BEFORE modifying the range.
Public Function SaveState(ByVal Target As Range, ByVal ActionName As String, Optional ByVal CaptureMode As UndoCaptureMode = UndoCaptureFull) As Boolean
    Dim tracker As Object: Set tracker = Infra_Error.Track("SaveState")
    Dim links As Variant
    Dim undoRange As Range
    Dim formulaCells As Range
    Dim foundCell As Range
    Dim firstAddress As String
    Dim extCells As Collection
    Dim c As Variant
    Dim i As Long
    Dim area As Range
    On Error GoTo ErrHandler
    
    If Target Is Nothing Then GoTo CleanExit
    
    ' Detect if the target range contains any legacy CSE array formulas.
    ' If it does, we must fallback to UndoCaptureFull because formula/value assignment
    ' via .Formula2 cannot restore CSE array boundaries.
    Dim actualCaptureMode As UndoCaptureMode
    actualCaptureMode = CaptureMode
    
    If CaptureMode = UndoCaptureFormulaOnly Then
        Dim hasLegacyArray As Boolean
        hasLegacyArray = False
        On Error Resume Next
        If IsNull(Target.HasArray) Then
            hasLegacyArray = True
        ElseIf Target.HasArray Then
            hasLegacyArray = True
        End If
        On Error GoTo ErrHandler
        
        If hasLegacyArray Then
            actualCaptureMode = UndoCaptureFull
        End If
    End If
    
    Dim captureRange As Range
    Set captureRange = Infra_CommandSupport.GetSafeProcessingRange(Target, Infra_Config.MAX_UNDO_CELLS, False)
    If captureRange Is Nothing Then GoTo CleanExit

    ' Double check size after intersection (if the intersection itself is still too large)
    If captureRange.Cells.CountLarge > Infra_Config.MAX_UNDO_CELLS Then
        Debug.Print "BEAVER [UNDO]: Restrained capture range is still too large to capture safely (" & captureRange.Cells.CountLarge & " cells). Skipping undo registration."
        GoTo CleanExit
    End If
    
    Dim targetWb As Workbook
    Set targetWb = Target.Worksheet.Parent
    
    If actualCaptureMode = UndoCaptureValueAndFormat And captureRange.Cells.CountLarge > MEMORY_UNDO_MAX_CELLS Then
        actualCaptureMode = UndoCaptureFull
    End If

    m_UseMemoryUndo = False
    If (actualCaptureMode = UndoCaptureFormulaOnly Or actualCaptureMode = UndoCaptureFormatOnly Or actualCaptureMode = UndoCaptureValueOnly Or actualCaptureMode = UndoCaptureMergeAndValues Or actualCaptureMode = UndoCaptureValueAndFormat) And captureRange.Cells.CountLarge <= MEMORY_UNDO_MAX_CELLS Then
        m_UseMemoryUndo = True
        Set m_MemoryValues = New Collection
        Set m_MemoryFormulas = New Collection
        Set m_MemoryFormats = New Collection
        Set m_MemoryHasFormulas = New Collection
        Set m_MemoryMergeAddresses = New Collection

        If actualCaptureMode = UndoCaptureMergeAndValues Then
            Dim mergedAreas As Collection
            Set mergedAreas = Infra_CommandSupport.CollectMergedAreas(captureRange)
            Dim mArea As Range
            For Each mArea In mergedAreas
                m_MemoryMergeAddresses.Add mArea.Address
            Next mArea
        End If

        For Each area In captureRange.Areas
            If actualCaptureMode = UndoCaptureValueOnly Then
                m_MemoryValues.Add area.Value2
                m_MemoryFormulas.Add Empty
                m_MemoryFormats.Add Empty
                m_MemoryHasFormulas.Add False
            ElseIf actualCaptureMode = UndoCaptureFormatOnly Then
                m_MemoryValues.Add Empty
                m_MemoryFormulas.Add Empty
                Dim fmtOnlyVal As Variant
                fmtOnlyVal = area.NumberFormat
                If IsNull(fmtOnlyVal) Then
                    Dim fmtOnlyRuns As New Collection
                    CaptureAreaFormatsRecursive area, fmtOnlyRuns
                    m_MemoryFormats.Add fmtOnlyRuns
                Else
                    m_MemoryFormats.Add CStr(fmtOnlyVal)
                End If
                m_MemoryHasFormulas.Add False
            ElseIf actualCaptureMode = UndoCaptureValueAndFormat Then
                m_MemoryValues.Add area.Value2
                m_MemoryFormulas.Add Empty
                Dim valFmt As Variant
                valFmt = area.NumberFormat
                If IsNull(valFmt) Then
                    Dim valFmtRuns As New Collection
                    CaptureAreaFormatsRecursive area, valFmtRuns
                    m_MemoryFormats.Add valFmtRuns
                Else
                    m_MemoryFormats.Add CStr(valFmt)
                End If
                m_MemoryHasFormulas.Add False
            ElseIf actualCaptureMode = UndoCaptureFormulaOnly Then
                m_MemoryValues.Add Empty
                m_MemoryFormats.Add Empty
                Dim areaHasFormulaOnly As Variant
                areaHasFormulaOnly = False
                On Error Resume Next
                areaHasFormulaOnly = area.HasFormula
                On Error GoTo ErrHandler
                If IsNull(areaHasFormulaOnly) Or (areaHasFormulaOnly = True) Then
                    m_MemoryHasFormulas.Add True
                    m_MemoryFormulas.Add area.Formula2
                Else
                    m_MemoryHasFormulas.Add False
                    m_MemoryFormulas.Add area.Value2
                End If
            ElseIf actualCaptureMode = UndoCaptureMergeAndValues Then
                m_MemoryValues.Add area.Value
                Dim areaHasF As Variant
                areaHasF = area.HasFormula
                If IsNull(areaHasF) Or (areaHasF = True) Then
                    m_MemoryHasFormulas.Add True
                    m_MemoryFormulas.Add area.Formula2
                Else
                    m_MemoryHasFormulas.Add False
                    m_MemoryFormulas.Add Empty
                End If
                m_MemoryFormats.Add Empty
            Else
                m_MemoryValues.Add area.Value
                m_MemoryFormulas.Add area.Formula2
                m_MemoryFormats.Add area.NumberFormat
                m_MemoryHasFormulas.Add True
            End If
        Next area

        m_MemWorkbookName = Target.Worksheet.Parent.Name
        m_MemWorksheetName = Target.Worksheet.Name
        m_MemAddress = captureRange.Address
        m_MemActionName = ActionName
        m_MemCaptureMode = actualCaptureMode
        m_PendingUndoAction = ActionName
        SaveState = True
        GoTo CleanExit
    End If

    Dim undoSh As Worksheet
    Set undoSh = GetUndoSheet()
    If undoSh Is Nothing Then
        Debug.Print "BEAVER [UNDO]: Could not access or create undo sheet in add-in. Skipping undo registration."
        GoTo CleanExit
    End If

    ' Clear previous undo data (targeted clear avoids clearing 17B cells)
    ClearUndoSheet undoSh
    m_LastUndoAddress = captureRange.Address
    
    ' Copy captureRange to Undo Sheet
    If actualCaptureMode = UndoCaptureFormulaOnly Then
        For Each area In captureRange.Areas
            Dim formulas As Variant
            formulas = area.Formula2
            
            If IsArray(formulas) Then
                Dim r As Long, col As Long
                For r = LBound(formulas, 1) To UBound(formulas, 1)
                    For col = LBound(formulas, 2) To UBound(formulas, 2)
                        Dim cellForm As Variant
                        cellForm = formulas(r, col)
                        If VarType(cellForm) = vbString Then
                            If Left$(cellForm, 1) = "=" And InStr(1, cellForm, "[", vbBinaryCompare) > 0 Then
                                formulas(r, col) = "__BEAVER_UNDO_FORMULA_PREFIX__" & cellForm
                            End If
                        End If
                    Next col
                Next r
                undoSh.Range(area.Address).Formula2 = formulas
            Else
                If VarType(formulas) = vbString Then
                    If Left$(formulas, 1) = "=" And InStr(1, formulas, "[", vbBinaryCompare) > 0 Then
                        formulas = "__BEAVER_UNDO_FORMULA_PREFIX__" & formulas
                    End If
                End If
                undoSh.Range(area.Address).Formula2 = formulas
            End If
        Next area
    ElseIf actualCaptureMode = UndoCaptureFormatOnly Then
        For Each area In captureRange.Areas
            Dim formats As Variant
            formats = area.NumberFormat
            undoSh.Range(area.Address).NumberFormat = formats
        Next area
    ElseIf actualCaptureMode = UndoCaptureValueOnly Then
        For Each area In captureRange.Areas
            undoSh.Range(area.Address).Value2 = area.Value2
        Next area
    Else
        For Each area In captureRange.Areas
            area.Copy Destination:=undoSh.Range(area.Address)
        Next area

        ' Prefix external formulas in the undo sheet to prevent external links from being active in the session.
        ' Fast check: only inspect LinkSources if captureRange actually contains formulas
        Dim rangeHasFormulas As Variant
        rangeHasFormulas = False
        On Error Resume Next
        rangeHasFormulas = captureRange.HasFormula
        On Error GoTo 0

        If IsNull(rangeHasFormulas) Or (rangeHasFormulas = True) Then
            On Error Resume Next
            links = ThisWorkbook.LinkSources(Type:=xlLinkTypeExcelLinks)
            On Error GoTo 0
        End If
        
        If Not IsEmpty(links) Then
            Set undoRange = undoSh.Range(captureRange.Address)
            If undoRange.CountLarge = 1 Then
                If undoRange.HasFormula Then
                    Set formulaCells = undoRange
                End If
            Else
                On Error Resume Next
                Set formulaCells = undoRange.SpecialCells(xlCellTypeFormulas)
                On Error GoTo 0
            End If
            
            If Not formulaCells Is Nothing Then
                Set extCells = New Collection
                Dim hasUndoExt As Boolean
                hasUndoExt = False
                
                If formulaCells.Cells.CountLarge = 1 Then
                    If InStr(1, formulaCells.Formula2, "[", vbBinaryCompare) > 0 Then
                        If IsActualExternalLink(formulaCells.Formula2) Then
                            extCells.Add formulaCells
                            hasUndoExt = True
                        End If
                    End If
                Else
                    On Error Resume Next
                    Set foundCell = formulaCells.Find(What:="[", LookIn:=xlFormulas, LookAt:=xlPart)
                    If Not foundCell Is Nothing Then
                        firstAddress = foundCell.Address
                        Do
                            If IsActualExternalLink(foundCell.Formula2) Then
                                extCells.Add foundCell
                                hasUndoExt = True
                            End If
                            Set foundCell = formulaCells.FindNext(foundCell)
                            If foundCell Is Nothing Then Exit Do
                        Loop While foundCell.Address <> firstAddress
                    End If
                    On Error GoTo 0
                End If
                
                If hasUndoExt Then
                    For Each c In extCells
                        c.Value = "__BEAVER_UNDO_FORMULA_PREFIX__" & c.Formula2
                    Next c
                End If
            End If
            
            ' Clean up any active external links created in ThisWorkbook (the add-in) due to the copy.
            ' Only run if ThisWorkbook is NOT the target workbook to prevent breaking links prematurely.
            If Not ThisWorkbook Is targetWb Then
                For i = LBound(links) To UBound(links)
                    On Error Resume Next
                    ThisWorkbook.BreakLink Name:=links(i), Type:=xlLinkTypeExcelLinks
                    On Error GoTo 0
                Next i
            End If
        End If
    End If

    StoreUndoMetadata Target.Worksheet.Parent.Name, Target.Worksheet.Name, captureRange.Address, ActionName, actualCaptureMode
    m_HasWorksheetUndoMetadata = True
    
    ' Stage the Undo macro (registration happens later)
    m_PendingUndoAction = ActionName
    
    ' Clean up clipboard
    Application.CutCopyMode = False
    
    SaveState = True

CleanExit:
    Exit Function
ErrHandler:
    ClearUndoMetadata
    SaveState = False
    Infra_Error.HandleError "SaveState", Err
    Resume CleanExit
End Function

' Captures the state of a range and registers an Undo action.
' If capture fails (e.g. range size exceeds safety limits), explicitly prompts or warns the user before proceeding.
' Returns True if the action should proceed, False if cancelled.
Public Function SaveStateOrConfirm(ByVal Target As Range, ByVal ActionName As String, Optional ByVal CaptureMode As UndoCaptureMode = UndoCaptureFull) As Boolean
    Dim tracker As Object: Set tracker = Infra_Error.Track("SaveStateOrConfirm")
    On Error GoTo ErrHandler

    SaveStateOrConfirm = True
    If Target Is Nothing Then GoTo CleanExit

    If Not SaveState(Target, ActionName, CaptureMode) Then
        SaveStateOrConfirm = Infra_Interaction.Confirm( _
            "The selected range is too large to support Undo for '" & ActionName & "'." & vbCrLf & vbCrLf & _
            "Do you want to proceed with the operation anyway?", _
            ActionName & " - Undo Warning", vbDefaultButton2)
    End If

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "SaveStateOrConfirm", Err
    SaveStateOrConfirm = False
    Resume CleanExit
End Function

' Saves the list of created named ranges for custom Undo.
Public Sub SaveCreatedNamesState(ByVal targetWb As Workbook, ByVal namesList As String)
    Dim tracker As Object: Set tracker = Infra_Error.Track("SaveCreatedNamesState")
    On Error GoTo ErrHandler
    
    ' Clear normal undo metadata and sheet contents
    Dim undoSh As Worksheet
    Set undoSh = GetUndoSheet()
    If Not undoSh Is Nothing Then ClearUndoSheet undoSh
    ClearUndoMetadata
    
    ' Save metadata
    SetUndoMetadataValue UNDO_META_WORKBOOK_NAME, targetWb.Name
    SetUndoMetadataValue UNDO_META_ACTION_NAME, "Create Named Ranges"
    SetUndoMetadataValue "BeaverUndoCreatedNames", namesList
    
    m_PendingUndoAction = "Create Named Ranges"
    
CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "SaveCreatedNamesState", Err
    Resume CleanExit
End Sub

' Registers the staged undo action with Excel. Called at the end of command execution.
Public Sub RegisterPendingUndo()
    Dim tracker As Object: Set tracker = Infra_Error.Track("RegisterPendingUndo")
    On Error GoTo ErrHandler
    
    If m_PendingUndoAction <> "" Then
        Application.OnUndo "Undo " & m_PendingUndoAction, "Infra_Undo.PerformUndo"
        m_PendingUndoAction = ""
    End If

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "RegisterPendingUndo", Err
    Resume CleanExit
End Sub

' Clears any staged undo action.
Public Sub ClearPendingUndo()
    Dim tracker As Object: Set tracker = Infra_Error.Track("ClearPendingUndo")
    On Error GoTo ErrHandler
    
    m_PendingUndoAction = ""
    m_UseMemoryUndo = False
    m_MemWorkbookName = vbNullString
    m_MemWorksheetName = vbNullString
    m_MemAddress = vbNullString
    m_MemActionName = vbNullString
    m_MemCaptureMode = UndoCaptureFull
    Set m_MemoryValues = Nothing
    Set m_MemoryFormulas = Nothing
    Set m_MemoryFormats = Nothing
    Set m_MemoryHasFormulas = Nothing
    Set m_MemoryMergeAddresses = Nothing

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "ClearPendingUndo", Err
    Resume CleanExit
End Sub

' Restores the saved state. Triggered by Excel's Undo.
Public Sub PerformUndo()
    Dim tracker As Object: Set tracker = Infra_Error.Track("PerformUndo")
    On Error GoTo ErrHandler
    
    ' Fast path for in-memory undo (no metadata Name evaluation or _BeaverUndo sheet touch)
    If m_UseMemoryUndo And Not m_MemoryValues Is Nothing And Len(m_MemWorkbookName) > 0 And Len(m_MemWorksheetName) > 0 And Len(m_MemAddress) > 0 Then
        Dim memWb As Workbook
        On Error Resume Next
        Set memWb = Workbooks(m_MemWorkbookName)
        If memWb Is Nothing Then Set memWb = ActiveWorkbook
        Dim memWs As Worksheet
        If Not memWb Is Nothing Then Set memWs = memWb.Worksheets(m_MemWorksheetName)
        On Error GoTo ErrHandler
        If memWs Is Nothing Then GoTo CleanExit

        Dim memRange As Range
        Set memRange = memWs.Range(m_MemAddress)

        Dim memGuard As New Infra_AppStateGuard
        memGuard.ApplySilent
        memGuard.TrackWorksheet memWs

        If m_MemCaptureMode = UndoCaptureMergeAndValues Then
            memRange.UnMerge
        End If

        Dim areaObj As Range
        Dim areaIdx As Long
        areaIdx = 1
        For Each areaObj In memRange.Areas
            If m_MemCaptureMode = UndoCaptureFormulaOnly Then
                If m_MemoryHasFormulas(areaIdx) = True Then
                    areaObj.Formula2 = m_MemoryFormulas(areaIdx)
                Else
                    areaObj.Value2 = m_MemoryFormulas(areaIdx)
                End If
            ElseIf m_MemCaptureMode = UndoCaptureFormatOnly Then
                RestoreFormatEntry memWs, areaObj, m_MemoryFormats(areaIdx)
            ElseIf m_MemCaptureMode = UndoCaptureValueOnly Then
                areaObj.Value2 = m_MemoryValues(areaIdx)
            ElseIf m_MemCaptureMode = UndoCaptureValueAndFormat Then
                RestoreFormatEntry memWs, areaObj, m_MemoryFormats(areaIdx)
                areaObj.Value2 = m_MemoryValues(areaIdx)
            ElseIf m_MemCaptureMode = UndoCaptureMergeAndValues Then
                If m_MemoryHasFormulas(areaIdx) = True Then
                    areaObj.Formula2 = m_MemoryFormulas(areaIdx)
                Else
                    areaObj.Value = m_MemoryValues(areaIdx)
                End If
            Else
                areaObj.Value = m_MemoryValues(areaIdx)
                RestoreFormatEntry memWs, areaObj, m_MemoryFormats(areaIdx)
            End If
            areaIdx = areaIdx + 1
        Next areaObj

        If m_MemCaptureMode = UndoCaptureMergeAndValues And Not m_MemoryMergeAddresses Is Nothing Then
            Dim mAddr As Variant
            For Each mAddr In m_MemoryMergeAddresses
                memWs.Range(CStr(mAddr)).Merge
            Next mAddr
        End If

        Set m_MemoryValues = Nothing
        Set m_MemoryFormulas = Nothing
        Set m_MemoryFormats = Nothing
        Set m_MemoryHasFormulas = Nothing
        Set m_MemoryMergeAddresses = Nothing
        m_UseMemoryUndo = False
        m_MemWorkbookName = vbNullString
        m_MemWorksheetName = vbNullString
        m_MemAddress = vbNullString
        m_MemActionName = vbNullString
        m_MemCaptureMode = UndoCaptureFull
        If m_HasWorksheetUndoMetadata Then
            ClearUndoMetadata
            m_HasWorksheetUndoMetadata = False
        End If

        On Error Resume Next
        memRange.Select
        On Error GoTo ErrHandler
        GoTo CleanExit
    End If

    Dim actionName As String: actionName = GetUndoMetadataValue(UNDO_META_ACTION_NAME)
    Dim wbName As String: wbName = GetUndoMetadataValue(UNDO_META_WORKBOOK_NAME)
    
    If actionName = "Create Named Ranges" Then
        Dim createdNamesStr As String
        createdNamesStr = GetUndoMetadataValue("BeaverUndoCreatedNames")
        
        Dim targetWb As Workbook
        On Error Resume Next
        Set targetWb = Workbooks(wbName)
        If targetWb Is Nothing Then Set targetWb = ActiveWorkbook
        On Error GoTo ErrHandler
        
        If Not targetWb Is Nothing And createdNamesStr <> "" Then
            Dim namesArr() As String
            namesArr = Split(createdNamesStr, ";")
            
            Dim i As Long
            For i = LBound(namesArr) To UBound(namesArr)
                Dim nameToDelete As String
                nameToDelete = namesArr(i)
                If nameToDelete <> "" Then
                    On Error Resume Next
                    targetWb.Names(nameToDelete).Delete
                    On Error GoTo ErrHandler
                End If
            Next i
        End If
        
        DeleteUndoMetadataValue "BeaverUndoCreatedNames"
        ClearUndoMetadata
        GoTo CleanExit
    End If
    
    Dim wsName As String: wsName = GetUndoMetadataValue(UNDO_META_WORKSHEET_NAME)
    Dim addr As String: addr = GetUndoMetadataValue(UNDO_META_ADDRESS_NAME)
    Dim capModeStr As String: capModeStr = GetUndoMetadataValue(UNDO_META_CAPTURE_MODE)
    Dim capMode As UndoCaptureMode
    If capModeStr <> "" Then
        capMode = CInt(capModeStr)
    End If
    
    If wbName = "" Or wsName = "" Or addr = "" Then GoTo CleanExit
    
    Set targetWb = Nothing
    On Error Resume Next
    Set targetWb = Workbooks(wbName)
    If targetWb Is Nothing Then
        ' Fallback: maybe it's the active workbook?
        Set targetWb = ActiveWorkbook
    End If
    If targetWb Is Nothing Then
        ' Fallback: maybe it's the active workbook?
        Set targetWb = ActiveWorkbook
    End If
    
    Dim targetWs As Worksheet
    Set targetWs = targetWb.Worksheets(wsName)
    If targetWs Is Nothing Then GoTo CleanExit
    On Error GoTo ErrHandler
    
    Dim undoSh As Worksheet
    Set undoSh = GetUndoSheet()
    If undoSh Is Nothing Then GoTo CleanExit
    
    Dim targetRange As Range
    Set targetRange = targetWs.Range(addr)

    Dim undoGuard As New Infra_AppStateGuard
    undoGuard.ApplySilent
    undoGuard.TrackWorksheet targetWs

    ' Restore data
    Dim area As Range
    For Each area In targetRange.Areas
        If capMode = UndoCaptureFormulaOnly Then
            area.Formula2 = undoSh.Range(area.Address).Formula2
        ElseIf capMode = UndoCaptureFormatOnly Then
            area.NumberFormat = undoSh.Range(area.Address).NumberFormat
        ElseIf capMode = UndoCaptureValueOnly Then
            area.Value2 = undoSh.Range(area.Address).Value2
        Else
            undoSh.Range(area.Address).Copy Destination:=area
        End If
    Next area

    ' Restore formulas by replacing the prefix back to empty string
    If capMode <> UndoCaptureFormatOnly Then
        On Error Resume Next
        targetRange.Replace What:="__BEAVER_UNDO_FORMULA_PREFIX__", Replacement:="", LookAt:=xlPart, SearchOrder:=xlByRows, MatchCase:=False, SearchFormat:=False, ReplaceFormat:=False
        On Error GoTo ErrHandler
    End If

    ' Clear undo sheet to prevent accidental double-restore
    ClearUndoSheet undoSh
    ClearUndoMetadata
    Application.CutCopyMode = False
    
    ' Select the restored range
    On Error Resume Next
    targetRange.Select
    On Error GoTo ErrHandler

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "PerformUndo", Err
    Resume CleanExit
End Sub

' Clears only the previously used area on the hidden undo sheet instead of 17B cells.
Private Sub ClearUndoSheet(ByVal undoSh As Worksheet)
    On Error Resume Next
    If undoSh Is Nothing Then Exit Sub
    If Len(m_LastUndoAddress) > 0 Then
        undoSh.Range(m_LastUndoAddress).Clear
        m_LastUndoAddress = vbNullString
    ElseIf undoSh.UsedRange.Cells.CountLarge > 1 Or Not IsEmpty(undoSh.Cells(1, 1).Value2) Then
        undoSh.UsedRange.Clear
    End If
    On Error GoTo 0
End Sub

' Returns (and creates if necessary) the hidden undo sheet in the specified workbook.
Private Function GetUndoSheet() As Worksheet
    ' Internal helper - always use ThisWorkbook to avoid modifying user's workbook structure
    On Error Resume Next
    Set GetUndoSheet = ThisWorkbook.Worksheets(UNDO_SHEET_NAME)
    If GetUndoSheet Is Nothing Then
        Set GetUndoSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        GetUndoSheet.Name = UNDO_SHEET_NAME
        GetUndoSheet.Visible = xlSheetVeryHidden
    End If
    On Error GoTo 0
End Function

Private Sub CaptureAreaFormatsRecursive(ByVal subRange As Range, ByVal fmtRuns As Collection)
    If subRange Is Nothing Then Exit Sub

    Dim fmtVal As Variant
    fmtVal = subRange.NumberFormat
    If Not IsNull(fmtVal) Then
        If VarType(fmtVal) = vbString Then
            fmtRuns.Add Array(subRange.Address(False, False), CStr(fmtVal))
        End If
        Exit Sub
    End If

    If subRange.Cells.CountLarge = 1 Then Exit Sub

    Dim rowCnt As Long, colCnt As Long
    rowCnt = subRange.Rows.Count
    colCnt = subRange.Columns.Count

    If colCnt > 1 Then
        If rowCnt > 1 And colCnt <= 16 Then
            Dim cIdx As Long
            For cIdx = 1 To colCnt
                CaptureAreaFormatsRecursive subRange.Columns(cIdx), fmtRuns
            Next cIdx
        Else
            Dim midCol As Long
            midCol = colCnt \ 2
            CaptureAreaFormatsRecursive subRange.Resize(, midCol), fmtRuns
            CaptureAreaFormatsRecursive subRange.Offset(, midCol).Resize(, colCnt - midCol), fmtRuns
        End If
        Exit Sub
    End If

    If rowCnt > 16 Then
        Dim midRow As Long
        midRow = rowCnt \ 2
        CaptureAreaFormatsRecursive subRange.Resize(midRow), fmtRuns
        CaptureAreaFormatsRecursive subRange.Offset(midRow).Resize(rowCnt - midRow), fmtRuns
    Else
        Dim rIdx As Long
        For rIdx = 1 To rowCnt
            Dim cellRng As Range
            Set cellRng = subRange.Cells(rIdx, 1)
            Dim cellFmt As Variant
            cellFmt = cellRng.NumberFormat
            If VarType(cellFmt) = vbString Then
                fmtRuns.Add Array(cellRng.Address(False, False), CStr(cellFmt))
            End If
        Next rIdx
    End If
End Sub

Private Sub RestoreFormatEntry(ByVal targetWs As Worksheet, ByVal areaObj As Range, ByVal fmtEntry As Variant)
    If IsObject(fmtEntry) Then
        Dim fmtRun As Variant
        For Each fmtRun In fmtEntry
            targetWs.Range(CStr(fmtRun(0))).NumberFormat = CStr(fmtRun(1))
        Next fmtRun
    ElseIf VarType(fmtEntry) = vbString Then
        areaObj.NumberFormat = CStr(fmtEntry)
    End If
End Sub

Private Sub StoreUndoMetadata(ByVal WorkbookName As String, ByVal WorksheetName As String, ByVal AddressText As String, ByVal ActionName As String, ByVal CaptureMode As UndoCaptureMode)
    Dim tracker As Object: Set tracker = Infra_Error.Track("StoreUndoMetadata")
    On Error GoTo ErrHandler

    SetUndoMetadataValue UNDO_META_WORKBOOK_NAME, WorkbookName
    SetUndoMetadataValue UNDO_META_WORKSHEET_NAME, WorksheetName
    SetUndoMetadataValue UNDO_META_ADDRESS_NAME, AddressText
    SetUndoMetadataValue UNDO_META_ACTION_NAME, ActionName
    SetUndoMetadataValue UNDO_META_CAPTURE_MODE, CStr(CaptureMode)

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "StoreUndoMetadata", Err
    Resume CleanExit
End Sub

Private Sub ClearUndoMetadata()
    DeleteUndoMetadataValue UNDO_META_WORKBOOK_NAME
    DeleteUndoMetadataValue UNDO_META_WORKSHEET_NAME
    DeleteUndoMetadataValue UNDO_META_ADDRESS_NAME
    DeleteUndoMetadataValue UNDO_META_ACTION_NAME
    DeleteUndoMetadataValue UNDO_META_CAPTURE_MODE
End Sub

Private Sub SetUndoMetadataValue(ByVal NameText As String, ByVal ValueText As String)
    Dim existingName As Name

    On Error Resume Next
    ThisWorkbook.Names(NameText).Delete
    On Error GoTo 0

    ThisWorkbook.Names.Add Name:=NameText, RefersTo:="=""" & Replace(ValueText, """", """""") & """", Visible:=False
End Sub

Private Sub DeleteUndoMetadataValue(ByVal NameText As String)
    On Error Resume Next
    ThisWorkbook.Names(NameText).Delete
    On Error GoTo 0
End Sub

Private Function GetUndoMetadataValue(ByVal NameText As String) As String
    Dim nameObj As Name
    Dim evaluatedValue As Variant

    On Error Resume Next
    Set nameObj = ThisWorkbook.Names(NameText)
    On Error GoTo 0

    If nameObj Is Nothing Then Exit Function

    On Error Resume Next
    evaluatedValue = Application.Evaluate(nameObj.RefersTo)
    On Error GoTo 0

    If Not IsError(evaluatedValue) Then
        GetUndoMetadataValue = CStr(evaluatedValue)
    End If
End Function

Private Function IsActualExternalLink(ByVal formulaText As String) As Boolean
    Dim openPos As Long
    Dim closePos As Long
    Dim innerText As String
    
    openPos = InStr(1, formulaText, "[", vbBinaryCompare)
    Do While openPos > 0
        closePos = InStr(openPos + 1, formulaText, "]", vbBinaryCompare)
        If closePos > openPos Then
            innerText = Mid$(formulaText, openPos + 1, closePos - openPos - 1)
            ' Check if it looks like a workbook filename (contains file extension .xls...)
            ' or is followed by ! (which indicates an external sheet reference like [Book1]Sheet1!)
            If InStr(1, innerText, ".xl", vbTextCompare) > 0 Or InStr(closePos + 1, formulaText, "!", vbBinaryCompare) = closePos + 1 Then
                IsActualExternalLink = True
                Exit Function
            End If
        End If
        openPos = InStr(openPos + 1, formulaText, "[", vbBinaryCompare)
    Loop
    IsActualExternalLink = False
End Function
