VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Infra_AppStateGuard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' @Module: Infra_AppStateGuard
' @Category: Infrastructure
' @Description: RAII-style wrapper for Excel's global application state.
' @Dependencies: Infra_AppState, Infra_Error

Private m_OriginalScreenUpdating As Boolean
Private m_OriginalEnableEvents As Boolean
Private m_OriginalDisplayAlerts As Boolean
Private m_OriginalCalculation As XlCalculation
Private m_PrevScreenUpdating As Boolean
Private m_PrevEnableEvents As Boolean
Private m_PrevDisplayAlerts As Boolean
Private m_PrevCalculation As XlCalculation
Private m_HasApplied As Boolean
Private m_ManagePrintComm As Boolean
Private m_PrevPrintComm As Boolean
Private m_HasPrintComm As Boolean
Private m_TrackedSheets As Collection
Private m_TrackedPageBreaks As Collection
Private m_OriginalView As XlWindowView
Private m_HasActiveWindow As Boolean

Private m_ScreenUpdating As Boolean
Private m_EnableEvents As Boolean
Private m_DisplayAlerts As Boolean
Private m_Calculation As XlCalculation

Private Sub Class_Initialize()
    Dim tracker As Object: Set tracker = Infra_Error.Track("Infra_AppStateGuard.Class_Initialize")
    On Error GoTo ErrHandler

    ' Capture Current State (Only query Excel Application object on outer-most guard level)
    If Infra_AppState.GuardNestingLevel = 0 Then
        With Application
            m_OriginalScreenUpdating = .ScreenUpdating
            m_OriginalEnableEvents = .EnableEvents
            m_OriginalDisplayAlerts = .DisplayAlerts
            m_OriginalCalculation = .Calculation
        End With
        Infra_AppState.OriginalScreenUpdating = m_OriginalScreenUpdating
        Infra_AppState.OriginalEnableEvents = m_OriginalEnableEvents
        Infra_AppState.OriginalDisplayAlerts = m_OriginalDisplayAlerts
        Infra_AppState.OriginalCalculation = m_OriginalCalculation
    Else
        m_OriginalScreenUpdating = Infra_AppState.OriginalScreenUpdating
        m_OriginalEnableEvents = Infra_AppState.OriginalEnableEvents
        m_OriginalDisplayAlerts = Infra_AppState.OriginalDisplayAlerts
        m_OriginalCalculation = Infra_AppState.OriginalCalculation
    End If

    ' Default to "Silent Mode" (Everything disabled/manual)
    m_ScreenUpdating = False
    m_EnableEvents = False
    m_DisplayAlerts = False
    m_Calculation = xlCalculationManual
    m_HasApplied = False
    m_ManagePrintComm = False
    m_HasPrintComm = False

    Infra_AppState.GuardNestingLevel = Infra_AppState.GuardNestingLevel + 1

CleanExit:
    Exit Sub

ErrHandler:
    Infra_Error.HandleError "Infra_AppStateGuard.Class_Initialize", Err
    Resume CleanExit
End Sub

Private Sub Class_Terminate()
    On Error Resume Next

    ' Restore tracked worksheets' DisplayPageBreaks
    If Not m_TrackedSheets Is Nothing And Not m_TrackedPageBreaks Is Nothing Then
        Dim idx As Long
        For idx = m_TrackedSheets.Count To 1 Step -1
            Dim trackedWs As Worksheet
            Set trackedWs = m_TrackedSheets(idx)
            If Not trackedWs Is Nothing Then
                Dim origPb As Boolean
                origPb = CBool(m_TrackedPageBreaks(idx))
                If trackedWs.DisplayPageBreaks <> origPb Then
                    trackedWs.DisplayPageBreaks = origPb
                End If
            End If
        Next idx
    End If

    ' Restore PrintCommunication if managed by this guard
    If m_HasPrintComm Then
        If Application.PrintCommunication <> m_PrevPrintComm Then
            Application.PrintCommunication = m_PrevPrintComm
        End If
    End If

    ' Restore ActiveWindow View
    If m_HasActiveWindow Then
        If Not ActiveWindow Is Nothing Then
            If ActiveWindow.View <> m_OriginalView Then
                ActiveWindow.View = m_OriginalView
            End If
        End If
    End If

    ' Clear active guard registration
    Infra_AppState.GuardNestingLevel = Infra_AppState.GuardNestingLevel - 1
    If Infra_AppState.GuardNestingLevel < 0 Then Infra_AppState.GuardNestingLevel = 0

    ' Restore application state: outer-most guard restores original state; inner guard restores its captured previous state
    If Infra_AppState.GuardNestingLevel = 0 Then
        With Application
            If .ScreenUpdating <> Infra_AppState.OriginalScreenUpdating Then .ScreenUpdating = Infra_AppState.OriginalScreenUpdating
            If .EnableEvents <> Infra_AppState.OriginalEnableEvents Then .EnableEvents = Infra_AppState.OriginalEnableEvents
            If .DisplayAlerts <> Infra_AppState.OriginalDisplayAlerts Then .DisplayAlerts = Infra_AppState.OriginalDisplayAlerts
            If .Calculation <> Infra_AppState.OriginalCalculation Then .Calculation = Infra_AppState.OriginalCalculation
        End With
    ElseIf m_HasApplied Then
        With Application
            If .ScreenUpdating <> m_PrevScreenUpdating Then .ScreenUpdating = m_PrevScreenUpdating
            If .EnableEvents <> m_PrevEnableEvents Then .EnableEvents = m_PrevEnableEvents
            If .DisplayAlerts <> m_PrevDisplayAlerts Then .DisplayAlerts = m_PrevDisplayAlerts
            If .Calculation <> m_PrevCalculation Then .Calculation = m_PrevCalculation
        End With
    End If
    On Error GoTo 0
End Sub

' --- Public properties (for direct access without interface if needed) ---
Public Property Get OriginalCalculation() As XlCalculation
    OriginalCalculation = m_OriginalCalculation
End Property

Public Property Get ScreenUpdating() As Boolean
    ScreenUpdating = m_ScreenUpdating
End Property
Public Property Let ScreenUpdating(ByVal val As Boolean)
    m_ScreenUpdating = val
End Property

Public Property Get EnableEvents() As Boolean
    EnableEvents = m_EnableEvents
End Property
Public Property Let EnableEvents(ByVal val As Boolean)
    m_EnableEvents = val
End Property

Public Property Get DisplayAlerts() As Boolean
    DisplayAlerts = m_DisplayAlerts
End Property
Public Property Let DisplayAlerts(ByVal val As Boolean)
    m_DisplayAlerts = val
End Property

Public Property Get Calculation() As XlCalculation
    Calculation = m_Calculation
End Property
Public Property Let Calculation(ByVal val As XlCalculation)
    m_Calculation = val
End Property

Public Property Let Silent(ByVal val As Boolean)
    m_ScreenUpdating = Not val
    m_EnableEvents = Not val
    m_DisplayAlerts = Not val
    m_Calculation = IIf(val, xlCalculationManual, xlCalculationAutomatic)
    UpdateState
End Property

Public Sub ApplySilent(Optional ByVal managePrintComm As Boolean = False)
    m_ScreenUpdating = False
    m_EnableEvents = False
    m_DisplayAlerts = False
    m_Calculation = xlCalculationManual
    m_ManagePrintComm = managePrintComm
    UpdateState
End Sub

Public Sub TrackWorksheet(ByVal ws As Worksheet)
    On Error Resume Next
    If ws Is Nothing Then Exit Sub

    If m_TrackedSheets Is Nothing Then
        Set m_TrackedSheets = New Collection
        Set m_TrackedPageBreaks = New Collection
    End If

    Dim item As Variant
    For Each item In m_TrackedSheets
        If item Is ws Then Exit Sub
    Next item

    Dim origPb As Boolean
    origPb = ws.DisplayPageBreaks
    m_TrackedSheets.Add ws
    m_TrackedPageBreaks.Add origPb

    If origPb Then
        ws.DisplayPageBreaks = False
    End If
    On Error GoTo 0
End Sub

Public Sub UpdateState()
    Dim tracker As Object: Set tracker = Infra_Error.Track("Infra_AppStateGuard.UpdateState")
    On Error GoTo ErrHandler

    With Application
        If Not m_HasApplied Then
            m_PrevScreenUpdating = .ScreenUpdating
            m_PrevEnableEvents = .EnableEvents
            m_PrevDisplayAlerts = .DisplayAlerts
            m_PrevCalculation = .Calculation
            m_HasApplied = True
        End If

        If .ScreenUpdating <> m_ScreenUpdating Then .ScreenUpdating = m_ScreenUpdating
        If .EnableEvents <> m_EnableEvents Then .EnableEvents = m_EnableEvents
        If .DisplayAlerts <> m_DisplayAlerts Then .DisplayAlerts = m_DisplayAlerts
        If .Calculation <> m_Calculation Then .Calculation = m_Calculation
    End With

    If Not m_ScreenUpdating Then
        On Error Resume Next
        If TypeName(ActiveSheet) = "Worksheet" Then
            TrackWorksheet ActiveSheet
        End If
        On Error GoTo ErrHandler
    End If

    If m_ManagePrintComm And Not m_HasPrintComm Then
        On Error Resume Next
        m_PrevPrintComm = Application.PrintCommunication
        If Err.Number = 0 Then
            m_HasPrintComm = True
            If m_PrevPrintComm Then Application.PrintCommunication = False
        End If
        Err.Clear
        On Error GoTo ErrHandler
    End If

CleanExit:
    Exit Sub

ErrHandler:
    Infra_Error.HandleError "Infra_AppStateGuard.UpdateState", Err
    Resume CleanExit
End Sub
