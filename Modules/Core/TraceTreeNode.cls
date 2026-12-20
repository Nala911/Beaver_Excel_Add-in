VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TraceTreeNode"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' @Module: TraceTreeNode
' @Category: Core
' @Description: Represents a hierarchical node in the Model Explorer precedent/dependent dependency tree.
' @ManagedBy: BeaverAddin Agent
' @Dependencies: None

Public NodeId As String
Public ParentNodeId As String
Public Direction As String
Public Depth As Long
Public WorkbookName As String
Public SheetName As String
Public AddressText As String
Public StartRow As Long
Public StartCol As Long
Public EndRow As Long
Public EndCol As Long
Public ContextLabel As String
Public DisplayValue As String
Public FormulaText As String
Public NodeKind As String
Public IsExpanded As Boolean
Public HasChildren As Boolean
Public ChildrenLoaded As Boolean
Public NamedRangeName As String
Public BranchKey As String
Public NoteText As String
Public Children As Collection

Private Sub Class_Initialize()
    Set Me.Children = New Collection
End Sub

Public Property Get LocationText() As String
    If Me.SheetName <> vbNullString And Me.AddressText <> vbNullString Then
        LocationText = FormatSheetPrefix(Me.SheetName) & "!" & Me.AddressText
    ElseIf Me.AddressText <> vbNullString Then
        LocationText = Me.AddressText
    Else
        LocationText = Me.NoteText
    End If
End Property

Private Function FormatSheetPrefix(ByVal nameText As String) As String
    If InStr(1, nameText, " ", vbBinaryCompare) > 0 Or _
       InStr(1, nameText, "-", vbBinaryCompare) > 0 Or _
       InStr(1, nameText, "'", vbBinaryCompare) > 0 Or _
       InStr(1, nameText, "&", vbBinaryCompare) > 0 Or _
       InStr(1, nameText, "(", vbBinaryCompare) > 0 Then
        FormatSheetPrefix = "'" & Replace(nameText, "'", "''") & "'"
    Else
        FormatSheetPrefix = nameText
    End If
End Function
