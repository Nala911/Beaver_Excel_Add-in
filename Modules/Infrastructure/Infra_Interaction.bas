Attribute VB_Name = "Infra_Interaction"
Option Explicit

' @Module: Infra_Interaction
' @Category: Infrastructure
' @Description: Centralized user interaction helpers for prompts, confirmations, and notifications.
' @ManagedBy: BeaverAddin Agent
' @Dependencies: Infra_Config, Infra_Error

Private Const OPTION_PICKER_FORM_NAME As String = "UI_OptionPicker"

Public Function ShowMessage(ByVal message As String, Optional ByVal style As VbMsgBoxStyle = vbInformation, Optional ByVal title As String = vbNullString) As VbMsgBoxResult
    Dim tracker As Object: Set tracker = Infra_Error.Track("ShowMessage")
    On Error GoTo ErrHandler

    Dim isTestRunning As Boolean
    isTestRunning = False
    On Error Resume Next
    isTestRunning = Test_Runner.IsRunning
    On Error GoTo 0

    Dim didEnableScreen As Boolean
    If Application.Visible And Not isTestRunning Then
        didEnableScreen = BeginModalInteraction()
        ShowMessage = MsgBox(message, style, ResolveTitle(title))
        EndModalInteraction didEnableScreen
    Else
        Debug.Print "BEAVER [INTERACTION]: (" & style & ") " & message
        If (style And vbYesNo) = vbYesNo Then
            ShowMessage = vbYes
        ElseIf (style And vbOKCancel) = vbOKCancel Then
            ShowMessage = vbOK
        ElseIf (style And vbRetryCancel) = vbRetryCancel Then
            ShowMessage = vbRetry
        ElseIf (style And vbAbortRetryIgnore) = vbAbortRetryIgnore Then
            ShowMessage = vbIgnore
        Else
            ShowMessage = vbOK
        End If
    End If

CleanExit:
    Exit Function

ErrHandler:
    Infra_Error.HandleError "ShowMessage", Err
    Resume CleanExit
End Function

Public Sub ShowInfo(ByVal message As String, Optional ByVal title As String = vbNullString)
    Dim tracker As Object: Set tracker = Infra_Error.Track("ShowInfo")
    On Error GoTo ErrHandler

    ShowMessage message, vbInformation, title

CleanExit:
    Exit Sub

ErrHandler:
    Infra_Error.HandleError "ShowInfo", Err
    Resume CleanExit
End Sub

Public Sub ShowWarning(ByVal message As String, Optional ByVal title As String = vbNullString)
    Dim tracker As Object: Set tracker = Infra_Error.Track("ShowWarning")
    On Error GoTo ErrHandler

    ShowMessage message, vbExclamation, title

CleanExit:
    Exit Sub

ErrHandler:
    Infra_Error.HandleError "ShowWarning", Err
    Resume CleanExit
End Sub

Public Sub ShowCritical(ByVal message As String, Optional ByVal title As String = vbNullString)
    Dim tracker As Object: Set tracker = Infra_Error.Track("ShowCritical")
    On Error GoTo ErrHandler

    ShowMessage message, vbCritical, title

CleanExit:
    Exit Sub

ErrHandler:
    Infra_Error.HandleError "ShowCritical", Err
    Resume CleanExit
End Sub

Public Function Confirm(ByVal message As String, Optional ByVal title As String = vbNullString, Optional ByVal defaultButton As VbMsgBoxStyle = vbDefaultButton1) As Boolean
    Dim tracker As Object: Set tracker = Infra_Error.Track("Confirm")
    On Error GoTo ErrHandler

    Confirm = (ShowMessage(message, vbQuestion + vbYesNo + defaultButton, title) = vbYes)

CleanExit:
    Exit Function

ErrHandler:
    Infra_Error.HandleError "Confirm", Err
    Resume CleanExit
End Function

Public Function PromptText(ByVal promptMsg As String, ByVal title As String, ByVal defaultText As String, ByRef outResult As String) As Boolean
    Dim tracker As Object: Set tracker = Infra_Error.Track("PromptText")
    On Error GoTo ErrHandler

    Dim isTestRunning As Boolean: isTestRunning = False
    On Error Resume Next
    isTestRunning = Test_Runner.IsRunning
    On Error GoTo ErrHandler

    If isTestRunning Then
        outResult = defaultText
        PromptText = True
        GoTo CleanExit
    End If

    Dim didEnableScreen As Boolean
    didEnableScreen = BeginModalInteraction()

    Dim result As String
    result = InputBox(promptMsg, ResolveTitle(title), defaultText)
    EndModalInteraction didEnableScreen
    If StrPtr(result) = 0 Then
        PromptText = False
    Else
        outResult = result
        PromptText = True
    End If

CleanExit:
    Exit Function

ErrHandler:
    Infra_Error.HandleError "PromptText", Err
    Resume CleanExit
End Function

Public Function PromptRange(ByVal promptMsg As String, ByVal title As String, ByRef outRange As Range, Optional ByVal defaultVal As Variant) As Boolean
    Dim tracker As Object: Set tracker = Infra_Error.Track("PromptRange")
    On Error GoTo ErrHandler

    Dim isTestRunning As Boolean: isTestRunning = False
    On Error Resume Next
    isTestRunning = Test_Runner.IsRunning
    On Error GoTo ErrHandler

    If isTestRunning Then
        PromptRange = False
        GoTo CleanExit
    End If

    Dim selectedRange As Range
    Dim didEnableScreen As Boolean
    didEnableScreen = BeginModalInteraction()

    On Error Resume Next
    If IsMissing(defaultVal) Then
        Set selectedRange = Application.InputBox(Prompt:=promptMsg, Title:=ResolveTitle(title), Type:=8)
    Else
        Set selectedRange = Application.InputBox(Prompt:=promptMsg, Title:=ResolveTitle(title), Default:=defaultVal, Type:=8)
    End If
    On Error GoTo ErrHandler
    EndModalInteraction didEnableScreen

    If selectedRange Is Nothing Then
        PromptRange = False
    Else
        Set outRange = selectedRange
        PromptRange = True
    End If

CleanExit:
    Exit Function

ErrHandler:
    Infra_Error.HandleError "PromptRange", Err
    Resume CleanExit
End Function

Public Function PromptOption(ByVal promptMsg As String, ByVal title As String, ByVal defaultChoice As String, ByVal options As Variant, ByRef outResult As String, Optional ByVal prefNamespace As String = vbNullString) As Boolean
    Dim tracker As Object: Set tracker = Infra_Error.Track("PromptOption")
    On Error GoTo ErrHandler

    Dim isTestRunning As Boolean: isTestRunning = False
    On Error Resume Next
    isTestRunning = Test_Runner.IsRunning
    On Error GoTo ErrHandler

    If isTestRunning Then
        outResult = defaultChoice
        PromptOption = True
        GoTo CleanExit
    End If

    Dim frm As Object
    Dim wasConfirmed As Boolean
    Dim selectedValue As String

    On Error Resume Next
    Set frm = VBA.UserForms.Add(OPTION_PICKER_FORM_NAME)
    On Error GoTo ErrHandler

    If frm Is Nothing Then
        Infra_Interaction.ShowCritical "Could not load the option picker form.", ResolveTitle(title)
        GoTo CleanExit
    End If

    Dim didEnableScreen As Boolean
    didEnableScreen = BeginModalInteraction()
    frm.ConfigureOptionPicker ResolveTitle(title), promptMsg, defaultChoice, options, prefNamespace
    frm.Show
    EndModalInteraction didEnableScreen

    On Error Resume Next
    wasConfirmed = frm.WasConfirmed
    If Err.Number <> 0 Then
        Err.Clear
        wasConfirmed = False
    ElseIf wasConfirmed Then
        selectedValue = frm.SelectedValue
        If Err.Number <> 0 Then
            Err.Clear
            wasConfirmed = False
        End If
    End If
    On Error GoTo ErrHandler

    If wasConfirmed Then
        outResult = selectedValue
        PromptOption = True
    End If

CleanExit:
    On Error Resume Next
    If Not frm Is Nothing Then Unload frm
    On Error GoTo 0
    Exit Function

ErrHandler:
    Infra_Error.HandleError "PromptOption", Err
    Resume CleanExit
End Function

Public Function PromptMultiOption( _
    ByVal promptMsg As String, _
    ByVal title As String, _
    ByVal options As Variant, _
    ByVal defaultChecked As Variant, _
    ByRef outSelectedIndices As Variant, _
    Optional ByVal prefNamespace As String = vbNullString, _
    Optional ByVal exclusivePrefixes As Variant) As Boolean
    
    Dim tracker As Object: Set tracker = Infra_Error.Track("PromptMultiOption")
    On Error GoTo ErrHandler

    Dim isTestRunning As Boolean: isTestRunning = False
    On Error Resume Next
    isTestRunning = Test_Runner.IsRunning
    On Error GoTo ErrHandler

    If isTestRunning Then
        Dim count As Long: count = 0
        Dim result() As Long
        Dim i As Long
        For i = LBound(defaultChecked) To UBound(defaultChecked)
            If defaultChecked(i) Then
                ReDim Preserve result(0 To count)
                result(count) = i
                count = count + 1
            End If
        Next i
        
        If count = 0 Then
            outSelectedIndices = Array()
        Else
            outSelectedIndices = result
        End If
        PromptMultiOption = True
        GoTo CleanExit
    End If

    Dim frm As Object
    Dim wasConfirmed As Boolean

    On Error Resume Next
    Set frm = VBA.UserForms.Add(OPTION_PICKER_FORM_NAME)
    On Error GoTo ErrHandler

    If frm Is Nothing Then
        Infra_Interaction.ShowCritical "Could not load the option picker form.", ResolveTitle(title)
        GoTo CleanExit
    End If

    Dim didEnableScreen As Boolean
    didEnableScreen = BeginModalInteraction()
    frm.ConfigureMultiOptionPicker ResolveTitle(title), promptMsg, options, defaultChecked, prefNamespace, exclusivePrefixes
    frm.Show
    EndModalInteraction didEnableScreen

    On Error Resume Next
    wasConfirmed = frm.WasConfirmed
    If Err.Number <> 0 Then
        Err.Clear
        wasConfirmed = False
    ElseIf wasConfirmed Then
        outSelectedIndices = frm.SelectedIndices
        If Err.Number <> 0 Then
            Err.Clear
            wasConfirmed = False
        End If
    End If
    On Error GoTo ErrHandler

    If wasConfirmed Then
        PromptMultiOption = True
    End If

CleanExit:
    On Error Resume Next
    If Not frm Is Nothing Then Unload frm
    On Error GoTo 0
    Exit Function

ErrHandler:
    Infra_Error.HandleError "PromptMultiOption", Err
    Resume CleanExit
End Function

Public Function PromptSaveAsPath(ByVal dialogTitle As String, ByVal initialPath As String, ByVal fileFilter As String, ByRef outPath As String) As Boolean
    Dim tracker As Object: Set tracker = Infra_Error.Track("PromptSaveAsPath")
    On Error GoTo ErrHandler

    Dim isTestRunning As Boolean: isTestRunning = False
    On Error Resume Next
    isTestRunning = Test_Runner.IsRunning
    On Error GoTo ErrHandler

    If isTestRunning Then
        outPath = initialPath
        PromptSaveAsPath = True
        GoTo CleanExit
    End If

    Dim selectedPath As Variant
    Dim didEnableScreen As Boolean
    didEnableScreen = BeginModalInteraction()

    selectedPath = Application.GetSaveAsFilename(InitialFileName:=initialPath, FileFilter:=fileFilter, Title:=ResolveTitle(dialogTitle))
    EndModalInteraction didEnableScreen
    If VarType(selectedPath) = vbBoolean Then
        If selectedPath = False Then GoTo CleanExit
    End If

    outPath = CStr(selectedPath)
    PromptSaveAsPath = (Len(Trim$(outPath)) > 0)

CleanExit:
    Exit Function

ErrHandler:
    Infra_Error.HandleError "PromptSaveAsPath", Err
    Resume CleanExit
End Function

Public Function PromptOpenPath(ByVal dialogTitle As String, ByVal initialPath As String, ByVal fileFilter As String, ByRef outPath As String) As Boolean
    Dim tracker As Object: Set tracker = Infra_Error.Track("PromptOpenPath")
    On Error GoTo ErrHandler

    Dim isTestRunning As Boolean: isTestRunning = False
    On Error Resume Next
    isTestRunning = Test_Runner.IsRunning
    On Error GoTo ErrHandler

    If isTestRunning Then
        outPath = initialPath
        PromptOpenPath = (Len(Trim$(outPath)) > 0)
        GoTo CleanExit
    End If

    Dim selectedPath As Variant
    Dim didEnableScreen As Boolean
    didEnableScreen = BeginModalInteraction()
    selectedPath = Application.GetOpenFilename(FileFilter:=fileFilter, Title:=ResolveTitle(dialogTitle))
    EndModalInteraction didEnableScreen
    If VarType(selectedPath) = vbBoolean Then
        If selectedPath = False Then GoTo CleanExit
    End If

    outPath = CStr(selectedPath)
    PromptOpenPath = (Len(Trim$(outPath)) > 0)

CleanExit:
    Exit Function

ErrHandler:
    Infra_Error.HandleError "PromptOpenPath", Err
    Resume CleanExit
End Function

' Formats a dialog or message box title consistently with the Add-in brand name.
' If dialogName is provided, returns "Add-in Name - dialogName"
' Otherwise returns "Add-in Name"
Public Function FormatTitle(Optional ByVal dialogName As String = vbNullString) As String
    Dim tracker As Object: Set tracker = Infra_Error.Track("FormatTitle")
    On Error GoTo ErrHandler

    Dim nameTrimmed As String
    nameTrimmed = Trim$(dialogName)
    If Len(nameTrimmed) > 0 Then
        FormatTitle = Infra_Config.ADDIN_NAME & " - " & nameTrimmed
    Else
        FormatTitle = Infra_Config.ADDIN_NAME
    End If

CleanExit:
    Exit Function

ErrHandler:
    Infra_Error.HandleError "FormatTitle", Err
    Resume CleanExit
End Function

Private Function ResolveTitle(ByVal explicitTitle As String) As String
    Dim tracker As Object: Set tracker = Infra_Error.Track("ResolveTitle")
    On Error GoTo ErrHandler

    Dim titleTrimmed As String
    titleTrimmed = Trim$(explicitTitle)
    If Len(titleTrimmed) > 0 Then
        If InStr(1, titleTrimmed, Infra_Config.ADDIN_NAME, vbTextCompare) = 1 Then
            ResolveTitle = titleTrimmed
        Else
            ResolveTitle = FormatTitle(titleTrimmed)
        End If
    Else
        ResolveTitle = FormatTitle()
    End If

CleanExit:
    Exit Function

ErrHandler:
    Infra_Error.HandleError "ResolveTitle", Err
    Resume CleanExit
End Function

Public Function GetUserPreference(ByVal section As String, ByVal key As String, Optional ByVal defaultVal As String = "") As String
    Dim tracker As Object: Set tracker = Infra_Error.Track("GetUserPreference")
    On Error GoTo ErrHandler

    GetUserPreference = GetSetting(appname:="BeaverAddin", section:=section, key:=key, Default:=defaultVal)

CleanExit:
    Exit Function
ErrHandler:
    Infra_Error.HandleError "GetUserPreference", Err
    GetUserPreference = defaultVal
    Resume CleanExit
End Function

Public Sub SaveUserPreference(ByVal section As String, ByVal key As String, ByVal value As String)
    Dim tracker As Object: Set tracker = Infra_Error.Track("SaveUserPreference")
    On Error GoTo ErrHandler

    SaveSetting appname:="BeaverAddin", section:=section, key:=key, setting:=value

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "SaveUserPreference", Err
    Resume CleanExit
End Sub

Private Function BeginModalInteraction() As Boolean
    On Error Resume Next
    Dim isTestRunning As Boolean
    isTestRunning = False
    isTestRunning = Test_Runner.IsRunning

    If Application.Visible And Not isTestRunning Then
        If Not Application.ScreenUpdating Then
            Application.ScreenUpdating = True
            BeginModalInteraction = True
        End If
    End If
    On Error GoTo 0
End Function

Private Sub EndModalInteraction(ByVal didEnableScreen As Boolean)
    On Error Resume Next
    If didEnableScreen Then
        Application.ScreenUpdating = False
    End If
    On Error GoTo 0
End Sub
