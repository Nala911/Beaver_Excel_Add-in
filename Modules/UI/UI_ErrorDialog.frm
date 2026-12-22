VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UI_ErrorDialog 
   Caption         =   "Beaver Error Report"
   ClientHeight    =   5480
   ClientLeft      =   100
   ClientTop       =   420
   ClientWidth     =   6800
   OleObjectBlob   =   "UI_ErrorDialog.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UI_ErrorDialog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' @Module: UI_ErrorDialog
' @Category: UI
' @Description: Modal error report dialog displaying copyable error code, breadcrumbs, and environment details.
' @ManagedBy: BeaverAddin Agent
' @Dependencies: Infra_Error

Private m_TxtReport As Object
Private m_LblBannerSub As Object
Private m_LblCopied As Object
Private m_ReportText As String

Public Sub ConfigureErrorReport(ByVal errorReport As String, Optional ByVal dialogTitle As String = "Beaver Error Report")
    Dim tracker As Object: Set tracker = Infra_Error.Track("ConfigureErrorReport")
    On Error GoTo ErrHandler

    m_ReportText = errorReport
    If dialogTitle <> vbNullString Then
        Me.Caption = dialogTitle
        If Not m_LblBannerSub Is Nothing Then
            m_LblBannerSub.Caption = dialogTitle & " - Copy details below to share with Antigravity."
        End If
    End If

    If Not m_TxtReport Is Nothing Then
        m_TxtReport.Text = errorReport
        On Error Resume Next
        m_TxtReport.SelStart = 0
        m_TxtReport.SelLength = Len(m_TxtReport.Text)
        On Error GoTo ErrHandler
    End If

    If Not m_LblCopied Is Nothing Then
        m_LblCopied.Caption = "Tip: Click 'Copy Error Details' and paste into Antigravity."
        m_LblCopied.ForeColor = RGB(100, 116, 139)
    End If

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "ConfigureErrorReport", Err
    Resume CleanExit
End Sub

Private Sub UserForm_Initialize()
    On Error GoTo ErrHandler

    On Error Resume Next
    Me.Controls("lblPrompt").Visible = False
    Me.Controls("lstHotkeys").Visible = False
    On Error GoTo ErrHandler

    Me.Width = 450
    Me.Height = 350
    Me.BackColor = RGB(248, 250, 252)

    Dim innerW As Double
    innerW = Me.InsideWidth
    Dim innerH As Double
    innerH = Me.InsideHeight

    ' Header Banner
    Dim pnlBanner As Object
    Set pnlBanner = Me.Controls.Add("Forms.Frame.1", "pnlBanner")
    pnlBanner.Left = 0
    pnlBanner.Top = 0
    pnlBanner.Width = innerW
    pnlBanner.Height = 44
    pnlBanner.BackColor = RGB(153, 27, 27)
    pnlBanner.BorderStyle = 0
    pnlBanner.SpecialEffect = 0

    Dim lblTitle As Object
    Set lblTitle = pnlBanner.Controls.Add("Forms.Label.1", "lblTitle")
    lblTitle.Caption = "BEAVER ERROR REPORT"
    lblTitle.Left = 12
    lblTitle.Top = 6
    lblTitle.Width = innerW - 24
    lblTitle.Height = 16
    lblTitle.ForeColor = RGB(255, 255, 255)
    lblTitle.Font.Name = "Segoe UI"
    lblTitle.Font.Bold = True
    lblTitle.Font.Size = 11

    Set m_LblBannerSub = pnlBanner.Controls.Add("Forms.Label.1", "lblBannerSub")
    m_LblBannerSub.Caption = "An unexpected error was caught safely. Copy the details below to share with Antigravity."
    m_LblBannerSub.Left = 12
    m_LblBannerSub.Top = 24
    m_LblBannerSub.Width = innerW - 24
    m_LblBannerSub.Height = 14
    m_LblBannerSub.ForeColor = RGB(254, 226, 226)
    m_LblBannerSub.Font.Name = "Segoe UI"
    m_LblBannerSub.Font.Size = 8.5

    ' Selectable Error Details TextBox
    Set m_TxtReport = Me.Controls.Add("Forms.TextBox.1", "txtReport")
    m_TxtReport.Left = 10
    m_TxtReport.Top = 52
    m_TxtReport.Width = innerW - 20
    m_TxtReport.Height = innerH - 102
    m_TxtReport.MultiLine = True
    m_TxtReport.WordWrap = True
    m_TxtReport.Locked = True
    m_TxtReport.ScrollBars = 2 ' fmScrollBarsVertical
    m_TxtReport.Font.Name = "Consolas"
    m_TxtReport.Font.Size = 8.5
    m_TxtReport.BackColor = RGB(255, 255, 255)

    ' Status Hint
    Set m_LblCopied = Me.Controls.Add("Forms.Label.1", "lblCopied")
    m_LblCopied.Caption = "Tip: Click 'Copy Error Details' and paste into Antigravity."
    m_LblCopied.Left = 10
    m_LblCopied.Top = innerH - 42
    m_LblCopied.Width = innerW - 210
    m_LblCopied.Height = 24
    m_LblCopied.Font.Name = "Segoe UI"
    m_LblCopied.Font.Size = 8
    m_LblCopied.ForeColor = RGB(100, 116, 139)

    ' Repurpose btnOK as "Copy Error Details" and btnCancel as "Close"
    With Me.btnOK
        .Visible = True
        .Caption = "Copy Error Details"
        .Width = 114
        .Height = 24
        .Left = innerW - 196
        .Top = innerH - 36
        .Default = True
    End With

    With Me.btnCancel
        .Visible = True
        .Caption = "Close"
        .Width = 70
        .Height = 24
        .Left = innerW - 78
        .Top = innerH - 36
        .Cancel = True
    End With

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "ConfigureErrorReport", Err
    Resume CleanExit
End Sub

Private Sub btnOK_Click()
    On Error Resume Next
    If Not m_TxtReport Is Nothing Then
        m_TxtReport.SetFocus
        m_TxtReport.SelStart = 0
        m_TxtReport.SelLength = Len(m_TxtReport.Text)
        m_TxtReport.Copy
        If Not m_LblCopied Is Nothing Then
            m_LblCopied.Caption = "Copied to clipboard! Paste into Antigravity."
            m_LblCopied.ForeColor = RGB(21, 128, 61)
        End If
    End If
    On Error GoTo 0
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub
