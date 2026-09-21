Attribute VB_Name = "Test_Feat_BankStatementCleaner"
Option Explicit

' @Module: Test_Feat_BankStatementCleaner
' @Category: Library
' @Description: Integration tests for Bank Statement Cleaner feature.
' @ManagedBy: BeaverAddin Agent
' @Dependencies: Test_Runner, Infra_Error, FeatCmd_BankStatementCleaner

Public Sub Test_BankStatementCleaner_NormalCleanup()
    Dim tracker As Object: Set tracker = Infra_Error.Track("Test_BankStatementCleaner_NormalCleanup")
    On Error GoTo ErrHandler

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets.Add
    ws.Name = "Test_Temp_BSC_Normal"
    ws.Columns("A:E").NumberFormat = "@"

    ' Setup header rows (rows 1-4 with Col E blank)
    ws.Range("A1").Value2 = "Bank Name Statement"
    ws.Range("A2").Value2 = "Account: 9876543210"
    ws.Range("A3").Value2 = "Period: Jan 2026"
    ws.Range("A4").Value2 = ""

    ' Setup table header (row 5: Col E has 'Credit Amount')
    ws.Range("A5").Value2 = "Date"
    ws.Range("B5").Value2 = "Description"
    ws.Range("C5").Value2 = "Debit"
    ws.Range("E5").Value2 = "Credit Amount"

    ' Setup data rows (rows 6-15)
    ws.Range("A6").Value2 = "2026-01-01"
    ws.Range("B6").Value2 = "Opening Balance"
    ws.Range("E6").Value2 = 5000

    ws.Range("A7").Value2 = "2026-01-02"
    ws.Range("B7").Value2 = "Rent payment"
    ws.Range("C7").Value2 = 1200
    ' Col E blank on row 7

    ws.Range("A8").Value2 = "2026-01-05"
    ws.Range("B8").Value2 = "Customer Deposit"
    ws.Range("E8").Value2 = 1500

    ws.Range("A15").Value2 = "Txn 15 Date"
    ws.Range("B15").Value2 = "Interest Paid"
    ws.Range("E15").Value2 = 25.5

    ' Setup footer rows (rows 16-19 with Col E blank)
    ws.Range("A16").Value2 = "Total Credits: 6525.50"
    ws.Range("A17").Value2 = "Closing Balance: 5325.50"
    ws.Range("A18").Value2 = "This is a computer generated statement."
    ws.Range("A19").Value2 = "Page 1 of 1"

    Dim cmd As New FeatCmd_BankStatementCleaner
    Dim success As Boolean
    success = cmd.CleanBankStatementSheet(ws, doSave:=False)

    Test_Runner.AssertTrue success, "Cleaner should return True on normal cleanup"
    Test_Runner.AssertEqual ws.Range("A1").Value2, "Date", "Row 1 should now be the former Row 5 header"
    Test_Runner.AssertEqual ws.Range("E1").Value2, "Credit Amount", "Row 1 Col E should be 'Credit Amount'"
    Test_Runner.AssertEqual ws.Range("A11").Value2, "Txn 15 Date", "Row 11 should now be the former Row 15 data row"
    Test_Runner.AssertEqual ws.Range("E11").Value2, 25.5, "Row 11 Col E should be 25.5"
    Test_Runner.AssertEqual ws.Range("A12").Value2, vbEmpty, "Row 12 should be empty (footer removed)"

    ' Cleanup
    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True

CleanExit:
    Exit Sub

ErrHandler:
    On Error Resume Next
    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    Infra_Error.HandleError "Test_BankStatementCleaner_NormalCleanup", Err
    Resume CleanExit
End Sub

Public Sub Test_BankStatementCleaner_EmptyColumnE()
    Dim tracker As Object: Set tracker = Infra_Error.Track("Test_BankStatementCleaner_EmptyColumnE")
    On Error GoTo ErrHandler

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets.Add
    ws.Name = "Test_Temp_BSC_Empty"

    ws.Range("A1").Value2 = "Row 1 without Col E"
    ws.Range("A2").Value2 = "Row 2 without Col E"

    Dim cmd As New FeatCmd_BankStatementCleaner
    Dim success As Boolean
    success = cmd.CleanBankStatementSheet(ws, doSave:=False)

    Test_Runner.AssertEqual success, False, "Cleaner should return False when Column E is empty"
    Test_Runner.AssertEqual ws.Range("A1").Value2, "Row 1 without Col E", "Row 1 should not be deleted when Col E is empty"

    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True

CleanExit:
    Exit Sub

ErrHandler:
    On Error Resume Next
    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    Infra_Error.HandleError "Test_BankStatementCleaner_EmptyColumnE", Err
    Resume CleanExit
End Sub

Public Sub Test_BankStatementCleaner_AlreadyClean()
    Dim tracker As Object: Set tracker = Infra_Error.Track("Test_BankStatementCleaner_AlreadyClean")
    On Error GoTo ErrHandler

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets.Add
    ws.Name = "Test_Temp_BSC_Clean"

    ws.Range("A1").Value2 = "Date"
    ws.Range("E1").Value2 = "Amount"
    ws.Range("A2").Value2 = "2026-01-01"
    ws.Range("E2").Value2 = 100
    ws.Range("A3").Value2 = "2026-01-02"
    ws.Range("E3").Value2 = 200

    Dim cmd As New FeatCmd_BankStatementCleaner
    Dim success As Boolean
    success = cmd.CleanBankStatementSheet(ws, doSave:=False)

    Test_Runner.AssertTrue success, "Cleaner should return True when already clean"
    Test_Runner.AssertEqual ws.Range("A1").Value2, "Date", "Row 1 should remain Date"
    Test_Runner.AssertEqual ws.Range("E3").Value2, 200, "Row 3 should remain 200"
    Test_Runner.AssertEqual ws.Range("A4").Value2, vbEmpty, "Row 4 should be empty"

    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True

CleanExit:
    Exit Sub

ErrHandler:
    On Error Resume Next
    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    Infra_Error.HandleError "Test_BankStatementCleaner_AlreadyClean", Err
    Resume CleanExit
End Sub

Public Sub Test_BankStatementCleaner_SaveInPlace()
    Dim tracker As Object: Set tracker = Infra_Error.Track("Test_BankStatementCleaner_SaveInPlace")
    On Error GoTo ErrHandler

    Dim tempWb As Workbook
    Set tempWb = Application.Workbooks.Add
    
    Dim tempPath As String
    tempPath = Environ$("TEMP") & "\test_beaver_bsc_" & Format$(Now(), "yyyymmddhhnnss") & ".xlsx"
    
    Application.DisplayAlerts = False
    tempWb.SaveAs Filename:=tempPath, FileFormat:=xlOpenXMLWorkbook
    Application.DisplayAlerts = True

    Dim ws As Worksheet
    Set ws = tempWb.Worksheets(1)
    ws.Range("A1").Value2 = "Header row"
    ws.Range("A2").Value2 = "Date"
    ws.Range("E2").Value2 = "Amount"
    ws.Range("A3").Value2 = "2026-01-01"
    ws.Range("E3").Value2 = 500
    ws.Range("A4").Value2 = "Footer row"

    Dim cmd As New FeatCmd_BankStatementCleaner
    Dim success As Boolean
    success = cmd.CleanBankStatementSheet(ws, doSave:=True)

    Test_Runner.AssertTrue success, "Cleaner should return True when saving in place"
    Test_Runner.AssertTrue tempWb.Saved, "Workbook should have Saved flag True after in-place save"
    Test_Runner.AssertEqual ws.Range("A1").Value2, "Date", "Row 1 should now be Date"
    Test_Runner.AssertEqual ws.Range("E1").Value2, "Amount", "Row 1 Col E should be Amount"
    Test_Runner.AssertEqual ws.Range("E2").Value2, 500, "Row 2 Col E should be 500"

    tempWb.Close SaveChanges:=False
    Set tempWb = Nothing

    On Error Resume Next
    Kill tempPath
    On Error GoTo 0

CleanExit:
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not tempWb Is Nothing Then
        tempWb.Close SaveChanges:=False
        Set tempWb = Nothing
    End If
    If Len(tempPath) > 0 Then Kill tempPath
    On Error GoTo 0
    Infra_Error.HandleError "Test_BankStatementCleaner_SaveInPlace", Err
    Resume CleanExit
End Sub
