Attribute VB_Name = "Test_Feat_ModelExplorer"
Option Explicit

' @Module: Test_Feat_ModelExplorer
' @Category: Test
' @Description: Comprehensive unit tests for Infra_FormulaParser, Infra_DependencyIndex, Infra_FormulaTracer, and FeatCmd_ModelExplorer.
' @ManagedBy: BeaverAddin Agent
' @Dependencies: Test_Runner, AppContainer, Infra_Error, Infra_FormulaParser, Infra_DependencyIndex, Infra_FormulaTracer, TraceReference, TraceTreeNode, FeatCmd_ModelExplorer

Public Sub Test_FormulaParser_AllReferenceTypes()
    Dim tracker As Object: Set tracker = Infra_Error.Track("Test_FormulaParser_AllReferenceTypes")
    On Error GoTo ErrHandler

    Dim refs As Collection

    ' 1. Local cells, ranges, string literal exclusion, #REF! ignoring, scientific notation 1E5
    Set refs = Infra_FormulaParser.ParseFormulaReferences("=B5+SUM($C$10:$C$20)+IF(D2=""Assumptions!Z99"",1E5,0)", "P&L", Nothing)
    Test_Runner.AssertEqual refs.Count, 3, "Should find exactly 3 refs (B5, C10:C20, D2) and ignore string literal & 1E5"
    Test_Runner.AssertEqual refs(1).TargetKey, "P&L!B5", "First ref should be P&L!B5"
    Test_Runner.AssertEqual refs(2).TargetKey, "P&L!C10:C20", "Second ref should be P&L!C10:C20"
    Test_Runner.AssertTrue refs(2).IsRange, "C10:C20 should be marked IsRange=True"
    Test_Runner.AssertEqual refs(3).TargetKey, "P&L!D2", "Third ref should be P&L!D2"

    ' 2. Quoted sheet names with spaces & escaped apostrophes, plus external workbook ref
    Set refs = Infra_FormulaParser.ParseFormulaReferences("='Income Statement'!$D$15 + 'Q1''26 Data'!A1:B5 + '[Budget.xlsx]Sales'!C3", "Main", Nothing)
    Test_Runner.AssertEqual refs.Count, 3, "Should parse quoted sheet, escaped apostrophe sheet, and external ref"
    Test_Runner.AssertEqual refs(1).SheetName, "Income Statement", "First sheet name should unquote cleanly"
    Test_Runner.AssertEqual refs(1).AddressText, "D15", "First address should normalize cleanly"
    Test_Runner.AssertEqual refs(2).SheetName, "Q1'26 Data", "Escaped apostrophe should unescape to single quote"
    Test_Runner.AssertEqual refs(2).AddressText, "A1:B5", "Range address should parse cleanly"
    Test_Runner.AssertTrue refs(3).IsExternal, "Third ref should be marked external"
    Test_Runner.AssertEqual refs(3).ExternalBook, "Budget.xlsx", "External book name should extract cleanly"

    ' 3. 3D Sheet span + full column reference + #REF! safety
    Set refs = Infra_FormulaParser.ParseFormulaReferences("=SUM(Jan:Mar!C5)+SUM(Assumptions!B:B)+#REF!", "Summary", Nothing)
    Test_Runner.AssertEqual refs.Count, 2, "Should parse 3D ref and full-column ref while ignoring #REF!"
    Test_Runner.AssertEqual refs(1).SheetName, "Jan", "3D start sheet should be Jan"
    Test_Runner.AssertEqual refs(1).EndSheetName, "Mar", "3D end sheet should be Mar"
    Test_Runner.AssertEqual refs(1).AddressText, "C5", "3D cell should be C5"
    Test_Runner.AssertEqual refs(2).SheetName, "Assumptions", "Unquoted sheet should be Assumptions"
    Test_Runner.AssertEqual refs(2).AddressText, "B:B", "Full-column address should be B:B"

    ' 4. Dynamic volatile detection (INDIRECT / OFFSET)
    Test_Runner.AssertTrue Infra_FormulaParser.ContainsVolatileDynamicFunction("=INDIRECT(""A""&B1)"), "Should detect INDIRECT"
    Test_Runner.AssertTrue Infra_FormulaParser.ContainsVolatileDynamicFunction("=SUM(OFFSET(C5,0,0,5,1))"), "Should detect OFFSET"
    Test_Runner.AssertTrue Not Infra_FormulaParser.ContainsVolatileDynamicFunction("=SUM(C5:C10)"), "Should not flag normal SUM as dynamic"

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "Test_FormulaParser_AllReferenceTypes", Err
    Resume CleanExit
End Sub

Public Sub Test_DependencyIndex_CrossSheetAndRangeContainment()
    Dim tracker As Object: Set tracker = Infra_Error.Track("Test_DependencyIndex_CrossSheetAndRangeContainment")
    On Error GoTo ErrHandler

    Dim wsAssump As Worksheet
    Dim wsRev As Worksheet
    Dim wsPL As Worksheet

    Set wsAssump = ThisWorkbook.Worksheets.Add
    wsAssump.Name = "Test_Idx_Assump"
    Set wsRev = ThisWorkbook.Worksheets.Add
    wsRev.Name = "Test_Idx_Rev"
    Set wsPL = ThisWorkbook.Worksheets.Add
    wsPL.Name = "Test_Idx_PL"

    ' Build multi-sheet mini financial model
    wsAssump.Range("A2").Value2 = "Unit Price"
    wsAssump.Range("B1").Value2 = "FY26"
    wsAssump.Range("B2").Value2 = 100

    wsAssump.Range("A3").Value2 = "Units Sold"
    wsAssump.Range("B3").Value2 = 50

    wsRev.Range("B4").Value2 = "FY26"
    wsRev.Range("A5").Value2 = "Product Sales"
    wsRev.Range("B5").Formula2 = "=Test_Idx_Assump!B2*Test_Idx_Assump!B3"
    wsRev.Range("A6").Value2 = "Service Sales"
    wsRev.Range("B6").Value2 = 2500

    wsPL.Range("C9").Value2 = "FY26"
    wsPL.Range("B10").Value2 = "Total Revenue"
    wsPL.Range("C10").Formula2 = "=SUM(Test_Idx_Rev!B5:B8)"
    wsPL.Range("B12").Value2 = "Tax Provision"
    wsPL.Range("C12").Formula2 = "=C10*0.25"

    ' Build in-memory index
    Dim idx As New Infra_DependencyIndex
    idx.BuildIndex ThisWorkbook, True

    Test_Runner.AssertTrue idx.IsBuilt, "Index should report IsBuilt=True"
    Test_Runner.AssertTrue idx.IndexedFormulaCount >= 3, "Index should count at least our 3 test formulas"

    ' 1. Direct exact-cell dependents of Assump!B2 -> should find Rev!B5
    Dim deps1 As Collection
    Set deps1 = idx.GetDirectDependentEntries(wsAssump.Name, 2, 2, 2, 2)
    Test_Runner.AssertEqual deps1.Count, 1, "Assump!B2 should have 1 direct dependent (Rev!B5)"
    Test_Runner.AssertEqual CStr(deps1(1)(0)), wsRev.Name, "Dependent sheet should be Test_Idx_Rev"
    Test_Runner.AssertEqual CStr(deps1(1)(3)), "B5", "Dependent address should be B5"

    ' 2. Range-containment dependent of Rev!B5 -> should find PL!C10 via SUM(B5:B8)
    Dim deps2 As Collection
    Set deps2 = idx.GetDirectDependentEntries(wsRev.Name, 5, 2, 5, 2)
    Test_Runner.AssertEqual deps2.Count, 1, "Rev!B5 should be caught inside SUM(B5:B8) in PL!C10"
    Test_Runner.AssertEqual CStr(deps2(1)(0)), wsPL.Name, "Range dependent sheet should be Test_Idx_PL"
    Test_Runner.AssertEqual CStr(deps2(1)(3)), "C10", "Range dependent address should be C10"

    ' 3. Downstream dependent of PL!C10 -> should find PL!C12
    Dim deps3 As Collection
    Set deps3 = idx.GetDirectDependentEntries(wsPL.Name, 10, 3, 10, 3)
    Test_Runner.AssertEqual deps3.Count, 1, "PL!C10 should have 1 direct dependent (PL!C12)"
    Test_Runner.AssertEqual CStr(deps3(1)(3)), "C12", "Downstream dependent should be C12"

CleanExit:
    On Error Resume Next
    Application.DisplayAlerts = False
    If Not wsAssump Is Nothing Then wsAssump.Delete
    If Not wsRev Is Nothing Then wsRev.Delete
    If Not wsPL Is Nothing Then wsPL.Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "Test_DependencyIndex_CrossSheetAndRangeContainment", Err
    Resume CleanExit
End Sub

Public Sub Test_FormulaTracer_MultiLevelTreeAndCircularAndHighlight()
    Dim tracker As Object: Set tracker = Infra_Error.Track("Test_FormulaTracer_MultiLevelTreeAndCircularAndHighlight")
    On Error GoTo ErrHandler

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets.Add
    ws.Name = "Test_Tracer_Model"

    ' Labels & Financial Model chain
    ws.Range("A2").Value2 = "Price"
    ws.Range("B1").Value2 = "FY26"
    ws.Range("B2").Value2 = 20
    ws.Range("B2").Interior.Color = RGB(200, 230, 255) ' Pre-existing fill to test highlight restore

    ws.Range("A3").Value2 = "Volume"
    ws.Range("B3").Value2 = 15

    ws.Range("A4").Value2 = "Sales"
    ws.Range("B4").Formula2 = "=B2*B3"

    ws.Range("A5").Value2 = "Total Net"
    ws.Range("B5").Formula2 = "=B4-50"

    ' Intentional circular pair (skip calc error or iterative)
    Dim origIter As Boolean
    origIter = Application.Iteration
    Application.Iteration = True
    ws.Range("D2").Formula2 = "=D3+1"
    ws.Range("D3").Formula2 = "=D2*0.1"

    Dim tracer As New Infra_FormulaTracer
    Dim root As TraceTreeNode
    Set root = tracer.StartTrace(ThisWorkbook, ws.Range("B5"), "PRECEDENT", True, 1)

    Test_Runner.AssertTrue Not root Is Nothing, "Root node should be created"
    Test_Runner.AssertEqual root.NodeKind, "FORMULA", "Root B5 should be FORMULA"
    Test_Runner.AssertEqual root.ContextLabel, "Total Net | FY26", "Auto-detected Row | Col label should match"
    Test_Runner.AssertTrue root.HasChildren, "B5 should have precedent children (B4)"
    Test_Runner.AssertEqual root.Children.Count, 1, "B5 should have 1 direct precedent (B4)"

    Dim childB4 As TraceTreeNode
    Set childB4 = root.Children(1)
    Test_Runner.AssertEqual childB4.AddressText, "B4", "Child should be B4"
    Test_Runner.AssertEqual childB4.ContextLabel, "Sales | FY26", "Child label should be Sales | FY26"

    ' Expand B4 deeper -> reaches B2 and B3 (inputs)
    tracer.ToggleNodeExpansion ThisWorkbook, childB4.NodeId
    Test_Runner.AssertTrue childB4.IsExpanded, "B4 should now be expanded"
    Test_Runner.AssertEqual childB4.Children.Count, 2, "B4 should expand to B2 and B3"
    Test_Runner.AssertEqual childB4.Children(1).NodeKind, "INPUT", "B2 should be INPUT"

    ' Check visible rows & filter "INPUTS"
    Dim allRows As Collection
    Set allRows = tracer.GetVisibleRows("ALL")
    Test_Runner.AssertEqual allRows.Count, 4, "Visible rows in ALL should be 4 (B5, B4, B2, B3)"

    ' Re-root onto B2 then step Back -> returns to B5
    tracer.StartTrace ThisWorkbook, ws.Range("B2"), "DEPENDENT", True, 1
    Test_Runner.AssertTrue tracer.CanGoBack, "Should be able to go Back after re-root"
    Test_Runner.AssertEqual tracer.CurrentRoot.Direction, "DEPENDENT", "Current direction after re-root should be DEPENDENT"
    Test_Runner.AssertTrue tracer.CurrentRoot.HasChildren, "B2 in DEPENDENT mode should have downstream child B4"

    Dim backNode As TraceTreeNode
    Set backNode = tracer.StepBack(ThisWorkbook)
    Test_Runner.AssertEqual backNode.AddressText, "B5", "StepBack should restore initial root B5"
    Test_Runner.AssertTrue tracer.CanGoForward, "CanGoForward should be True after StepBack"

    ' Circular protection test: expand D2 -> D3 -> D2 marked CIRCULAR
    Dim circRoot As TraceTreeNode
    Set circRoot = tracer.StartTrace(ThisWorkbook, ws.Range("D2"), "PRECEDENT", False, 1)
    Dim childD3 As TraceTreeNode
    Set childD3 = circRoot.Children(1)
    tracer.ExpandNode ThisWorkbook, childD3
    Test_Runner.AssertEqual childD3.Children.Count, 1, "D3 should reference D2"
    Test_Runner.AssertEqual childD3.Children(1).NodeKind, "CIRCULAR", "Cycle back to D2 must terminate with NodeKind=CIRCULAR"

    ' Highlight save & restore test
    Dim origColor As Long
    origColor = ws.Range("B2").Interior.Color
    tracer.ApplyTemporaryHighlight ws.Range("B2")
    Test_Runner.AssertTrue ws.Range("B2").Interior.Color <> origColor, "Highlight should temporarily change fill color"
    tracer.ClearTemporaryHighlight
    Test_Runner.AssertEqual ws.Range("B2").Interior.Color, origColor, "ClearTemporaryHighlight must restore exact original fill color"

    ' Unified bidirectional ("BOTH") mode on B4: SOURCES (B2, B3) + USED BY (B5)
    Dim unifiedRoot As TraceTreeNode
    Set unifiedRoot = tracer.StartTrace(ThisWorkbook, ws.Range("B4"), "BOTH", False, 1)
    Test_Runner.AssertEqual unifiedRoot.Children.Count, 2, "Unified BOTH mode should create 2 groups (SOURCES and USED BY)"
    Test_Runner.AssertEqual unifiedRoot.Children(1).NodeKind, "GROUP", "First group should be GROUP (SOURCES)"
    Test_Runner.AssertEqual unifiedRoot.Children(1).Children.Count, 2, "B4 SOURCES should contain B2 and B3"
    Test_Runner.AssertEqual unifiedRoot.Children(2).NodeKind, "GROUP", "Second group should be GROUP (USED BY)"
    Test_Runner.AssertEqual unifiedRoot.Children(2).Children.Count, 1, "B4 USED BY should contain B5"

    Dim bothRows As Collection
    Set bothRows = tracer.GetVisibleRows("ALL")
    Test_Runner.AssertEqual bothRows.Count, 5, "Unified tree rows: SOURCES(grp) + B2 + B3 + USED BY(grp) + B5 = 5 rows"

CleanExit:
    On Error Resume Next
    Application.Iteration = origIter
    Application.DisplayAlerts = False
    If Not ws Is Nothing Then ws.Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "Test_FormulaTracer_MultiLevelTreeAndCircularAndHighlight", Err
    Resume CleanExit
End Sub

Public Sub Test_FormulaParser_BatchAndColCache()
    Dim tracker As Object: Set tracker = Infra_Error.Track("Test_FormulaParser_BatchAndColCache")
    On Error GoTo ErrHandler

    ' Verify column cache across boundary columns
    Test_Runner.AssertEqual Infra_FormulaParser.ColNumberToLetters(1), "A", "Col 1 should be A"
    Test_Runner.AssertEqual Infra_FormulaParser.ColNumberToLetters(27), "AA", "Col 27 should be AA"
    Test_Runner.AssertEqual Infra_FormulaParser.ColNumberToLetters(16384), "XFD", "Col 16384 should be XFD"
    Test_Runner.AssertEqual Infra_FormulaParser.ColNumberToLetters(16384), "XFD", "Cached Col 16384 should match XFD"

    ' Verify ParseFormulaAreaBatch on mixed 2x2 array (formulas + values + blank)
    Dim arr(1 To 2, 1 To 2) As Variant
    arr(1, 1) = "=B2+B3"
    arr(1, 2) = 42
    arr(2, 1) = Empty
    arr(2, 2) = "=SUM(C1:C5)"

    Dim outCount As Long
    Dim entries As Variant
    entries = Infra_FormulaParser.ParseFormulaAreaBatch(arr, "SheetA", 10, 5, Nothing, 100, outCount)

    Test_Runner.AssertEqual outCount, 2, "Batch parser should extract exactly 2 formula cells"
    Test_Runner.AssertEqual CLng(entries(1)(0)), 10, "First formula row should be 10"
    Test_Runner.AssertEqual CLng(entries(1)(1)), 5, "First formula col should be 5"
    Test_Runner.AssertEqual CStr(entries(1)(2)), "E10", "First formula address should be E10"
    Test_Runner.AssertEqual entries(1)(4).Count, 2, "First formula should parse 2 precedents (B2, B3)"

    Test_Runner.AssertEqual CStr(entries(2)(2)), "F11", "Second formula address should be F11"
    Test_Runner.AssertEqual entries(2)(4).Count, 1, "Second formula should parse 1 precedent range (C1:C5)"

CleanExit:
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "Test_FormulaParser_BatchAndColCache", Err
    Resume CleanExit
End Sub

Public Sub Test_DependencyIndex_LazyLookupAnd3DAndNamedRange()
    Dim tracker As Object: Set tracker = Infra_Error.Track("Test_DependencyIndex_LazyLookupAnd3DAndNamedRange")
    On Error GoTo ErrHandler

    Dim wb As Workbook: Set wb = Workbooks.Add
    Dim wsJan As Worksheet: Set wsJan = wb.Worksheets(1): wsJan.Name = "Jan"
    Dim wsFeb As Worksheet: Set wsFeb = wb.Worksheets.Add(After:=wsJan): wsFeb.Name = "Feb"
    Dim wsMar As Worksheet: Set wsMar = wb.Worksheets.Add(After:=wsFeb): wsMar.Name = "Mar"
    Dim wsSum As Worksheet: Set wsSum = wb.Worksheets.Add(After:=wsMar): wsSum.Name = "Summary"

    wsFeb.Range("C5").Value2 = 250
    wb.Names.Add Name:="FebRate", RefersTo:="=Feb!$C$5"
    wsSum.Range("B2").Formula2 = "=SUM(Jan:Mar!C5)"
    wsSum.Range("B3").Formula2 = "=FebRate*2"
    wsSum.Range("B4").Formula2 = "=Feb!C5"

    Dim idx As New Infra_DependencyIndex
    idx.BuildIndex wb, True

    Test_Runner.AssertEqual idx.IndexedFormulaCount, 3&, "Lazy index should count 3 formula cells"

    ' Lazy GetFormulaEntry on demand
    Dim entryB2 As Variant
    entryB2 = idx.GetFormulaEntry("Summary", 2, 2)
    Test_Runner.AssertTrue Not IsEmpty(entryB2), "Lazy GetFormulaEntry should resolve Summary!B2"
    Test_Runner.AssertEqual CStr(entryB2(3)), "B2", "Entry address should be B2"

    ' Dependent query must catch 3D span (=SUM(Jan:Mar!C5)), Named Range (=FebRate*2), and trailing single-cell ref (=Feb!C5)
    Dim deps As Collection
    Set deps = idx.GetDirectDependentEntries("Feb", 5, 3, 5, 3)
    Test_Runner.AssertEqual deps.Count, 3&, "Feb!C5 should have 3 dependents (3D span B2 + Named Range B3 + trailing ref B4)"

CleanExit:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "Test_DependencyIndex_LazyLookupAnd3DAndNamedRange", Err
    Resume CleanExit
End Sub

Public Sub Test_DependencyIndex_HeavyWorkbookAndFanOutCap()
    Dim tracker As Object: Set tracker = Infra_Error.Track("Test_DependencyIndex_HeavyWorkbookAndFanOutCap")
    On Error GoTo ErrHandler

    Dim wb As Workbook: Set wb = Workbooks.Add
    Dim wsLedger As Worksheet: Set wsLedger = wb.Worksheets(1): wsLedger.Name = "Ledger"
    Dim wsProj As Worksheet: Set wsProj = wb.Worksheets.Add(After:=wsLedger): wsProj.Name = "Projection"
    Dim wsLocal As Worksheet: Set wsLocal = wb.Worksheets.Add(After:=wsProj): wsLocal.Name = "Summary"

    ' Seed Ledger data and 2,500 cross-sheet SUMIFS formulas referencing Ledger!B2:B50
    wsLedger.Range("A1:A50").Value2 = "Rev"
    wsLedger.Range("B1:B50").Value2 = 100
    wsLedger.Range("C5").Formula2 = "=B5*2"

    Dim fGrid(1 To 500, 1 To 5) As Variant
    Dim r As Long, c As Long
    For r = 1 To 500
        For c = 1 To 5
            fGrid(r, c) = "=SUMIFS(Ledger!$B$1:$B$50,Ledger!$A$1:$A$50,""Rev"")+" & CStr(r + c)
        Next c
    Next r
    wsProj.Range("A1:E500").Formula2 = fGrid

    ' Same-sheet and cross-sheet chain on Summary
    wsLocal.Range("B2").Value2 = 50
    wsLocal.Range("B3").Formula2 = "=B2*3"
    wsLocal.Range("B4").Formula2 = "=SUM(B2:B3)"

    Dim tStart As Double: tStart = Timer
    Dim tracer As New Infra_FormulaTracer
    Dim rootNode As TraceTreeNode
    Set rootNode = tracer.StartTrace(wb, wsLedger.Range("B5"), "BOTH", True, 1)
    Dim elapsed As Double: elapsed = Timer - tStart
    If elapsed < 0# Then elapsed = elapsed + 86400#

    Test_Runner.AssertTrue Not rootNode Is Nothing, "Heavy fan-out root trace should succeed"
    Test_Runner.AssertTrue elapsed < 5#, "Heavy 2,500-formula trace should finish quickly (< 5s), got " & Format$(elapsed, "0.00") & "s"
    Test_Runner.AssertTrue rootNode.Children.Count >= 2, "Unified BOTH trace should create SOURCES and USED BY groups"

    ' USED BY should cap cleanly at 200 items + 1 INFO node (201 children)
    Dim grpUsedBy As TraceTreeNode
    Set grpUsedBy = rootNode.Children(2)
    Test_Runner.AssertEqual grpUsedBy.Children.Count, 201&, "USED BY should cap at 200 dependents plus 1 INFO summary node"
    Test_Runner.AssertEqual grpUsedBy.Children(201).NodeKind, "INFO", "Last child on capped fan-out should be INFO node"

    ' Same-sheet native Dependent check on Summary!B2 must find B3 and B4
    Dim idx As New Infra_DependencyIndex
    idx.BuildIndex wb, True
    Test_Runner.AssertTrue idx.HasDirectDependent("Summary", 2, 2, 2, 2), "HasDirectDependent should detect same-sheet dependents on Summary!B2"
    Dim localDeps As Collection
    Set localDeps = idx.GetDirectDependentEntries("Summary", 2, 2, 2, 2)
    Test_Runner.AssertEqual localDeps.Count, 2&, "Summary!B2 should have 2 same-sheet dependents (B3, B4)"

CleanExit:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Exit Sub
ErrHandler:
    Infra_Error.HandleError "Test_DependencyIndex_HeavyWorkbookAndFanOutCap", Err
    Resume CleanExit
End Sub
