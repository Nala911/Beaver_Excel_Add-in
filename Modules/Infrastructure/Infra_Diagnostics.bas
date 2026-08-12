Attribute VB_Name = "Infra_Diagnostics"
Option Explicit

#If VBA7 Then
    Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
#Else
    Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
#End If

' @Module: Infra_Diagnostics
' @Category: Infrastructure
' @Description: Structured diagnostics logging for operations, warnings, and failures.
' @ManagedBy: BeaverAddin Agent
' @Dependencies: None

Private Const ENABLE_TRACE_LOGGING As Boolean = False

Public Function NextOperationId(ByVal procedureName As String) As String
    On Error Resume Next
    Randomize
    NextOperationId = Format$(Now, "yyyymmddhhnnss") & "_" & procedureName & "_" & Format$(CLng(Rnd() * 100000), "00000")
    On Error GoTo 0
End Function

Public Function GetPid() As Long
    GetPid = GetCurrentProcessId()
End Function

Public Sub LogOperationStart(ByVal operationId As String, ByVal procedureName As String)
    LogEvent "operation_start", procedureName, operationId, ""
End Sub

Public Sub LogOperationFinish(ByVal operationId As String, ByVal procedureName As String, ByVal elapsedSeconds As Double)
    LogEvent "operation_finish", procedureName, operationId, "{" & """elapsed_seconds"":" & Format$(elapsedSeconds, "0.000") & "}"
End Sub

Public Sub LogWarning(ByVal procedureName As String, ByVal detail As String)
    LogEvent "warning", procedureName, "", detail
End Sub

Public Sub LogError(ByVal procedureName As String, ByVal detail As String)
    LogEvent "error", procedureName, "", detail
End Sub

Public Function EscapeJson(ByVal value As String) As String
    Dim res As String
    res = Replace(value, "\", "\\")
    res = Replace(res, """", "\""")
    res = Replace(res, vbCrLf, "\n")
    res = Replace(res, vbCr, "\r")
    res = Replace(res, vbLf, "\n")
    res = Replace(res, vbTab, "\t")
    EscapeJson = res
End Function

Public Sub LogEvent(ByVal eventName As String, ByVal procedureName As String, ByVal operationId As String, ByVal detail As String)
    On Error Resume Next

    ' Performance optimization: Short circuit trace events if tracing is disabled
    If Not ENABLE_TRACE_LOGGING Then
        If eventName = "operation_start" Or eventName = "operation_finish" Then
            Exit Sub
        End If
    End If

    Dim lineText As String
    lineText = "{" & _
               """timestamp"":""" & Format$(Now, "yyyy-mm-dd hh:nn:ss") & """," & _
               """event"":""" & EscapeJson(eventName) & """," & _
               """procedure"":""" & EscapeJson(procedureName) & """"

    If operationId <> "" Then
        lineText = lineText & ",""op"":""" & EscapeJson(operationId) & """"
    End If
    
    If detail <> "" Then
        If Left$(detail, 1) = "{" And Right$(detail, 1) = "}" Then
            lineText = lineText & ",""payload"":" & detail
        Else
            lineText = lineText & ",""payload"":{""message"":""" & EscapeJson(detail) & """}"
        End If
    End If
    
    lineText = lineText & "}"

    Debug.Print lineText
    
    ' Only log operation start/finish trace events to disk if trace logging is enabled
    If ENABLE_TRACE_LOGGING Or (eventName <> "operation_start" And eventName <> "operation_finish") Then
        AppendLineToLog lineText
    End If
    On Error GoTo 0
End Sub

Private Sub AppendLineToLog(ByVal lineText As String)
    On Error Resume Next

    Static logStream As Object
    Static activeLogPath As String

    If logStream Is Nothing Or activeLogPath = "" Then
        Dim fso As Object
        Set fso = CreateObject("Scripting.FileSystemObject")
        activeLogPath = Environ$("TEMP") & "\BeaverAddin_" & GetCurrentProcessId() & ".log"
        Set logStream = fso.OpenTextFile(activeLogPath, 8, True)
    End If

    If Not logStream Is Nothing Then
        logStream.WriteLine lineText
    End If
    On Error GoTo 0
End Sub

Public Function TimerElapsedSeconds(ByVal startedAt As Double) As Double
    TimerElapsedSeconds = Timer - startedAt
    If TimerElapsedSeconds < 0 Then
        TimerElapsedSeconds = TimerElapsedSeconds + 86400#
    End If
End Function
