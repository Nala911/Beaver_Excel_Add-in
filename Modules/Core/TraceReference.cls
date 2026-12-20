VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TraceReference"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' @Module: TraceReference
' @Category: Core
' @Description: Represents a parsed cell, range, named range, 3D, or external reference extracted from a formula.
' @ManagedBy: BeaverAddin Agent
' @Dependencies: None

Public SheetName As String
Public EndSheetName As String
Public AddressText As String
Public IsExternal As Boolean
Public ExternalBook As String
Public NamedRangeName As String
Public IsRange As Boolean
Public IsVolatileDynamic As Boolean
Public RawToken As String
Public R1 As Long
Public C1 As Long
Public R2 As Long
Public C2 As Long
Public HasBounds As Boolean

Public Property Get TargetKey() As String
    If Me.IsExternal Then
        TargetKey = "[" & Me.ExternalBook & "]" & Me.SheetName & "!" & Me.AddressText
    ElseIf Me.EndSheetName <> vbNullString Then
        TargetKey = Me.SheetName & ":" & Me.EndSheetName & "!" & Me.AddressText
    Else
        TargetKey = Me.SheetName & "!" & Me.AddressText
    End If
End Property
