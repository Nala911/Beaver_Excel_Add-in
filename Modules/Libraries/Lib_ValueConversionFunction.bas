Attribute VB_Name = "Lib_ValueConversionFunction"
Option Explicit

' @Module: Lib_ValueConversionFunction
' @Category: Library
' @Description: Pure helper functions for variant types, cell value parsing, and type conversions.
' @ManagedBy: BeaverAddin Agent
' @Dependencies: None

' Helper function to ensure any variant input (Range, Array, or Scalar) is converted to a 1-based 2D array.
' Excludes Infra_Error tracking to optimize grid formula CPU execution speed.
Public Function Ensure2DArray(ByVal InputVal As Variant) As Variant
    On Error GoTo ErrHandler

    Dim result() As Variant

    If IsObject(InputVal) Then
        If InputVal Is Nothing Then
            ReDim result(1 To 1, 1 To 1)
            result(1, 1) = Empty
            Ensure2DArray = result
            Exit Function
        End If
        If TypeOf InputVal Is Excel.Range Then
            Dim r As Range: Set r = InputVal
            If r.Cells.Count = 1 Then
                ReDim result(1 To 1, 1 To 1)
                result(1, 1) = r.Value2
                Ensure2DArray = result
            Else
                Ensure2DArray = r.Value2
            End If
            Exit Function
        End If
    End If

    If IsArray(InputVal) Then
        Dim dims As Long
        dims = GetArrayDims(InputVal)
        If dims = 1 Then
            Dim i As Long, lb As Long, ub As Long
            lb = LBound(InputVal)
            ub = UBound(InputVal)
            ReDim result(1 To (ub - lb + 1), 1 To 1)
            For i = lb To ub
                result(i - lb + 1, 1) = InputVal(i)
            Next i
            Ensure2DArray = result
        ElseIf dims = 2 Then
            ' Check if it is a 1-based 2D array. If not, normalize it to 1-based.
            Dim lb1 As Long, ub1 As Long, lb2 As Long, ub2 As Long
            lb1 = LBound(InputVal, 1)
            ub1 = UBound(InputVal, 1)
            lb2 = LBound(InputVal, 2)
            ub2 = UBound(InputVal, 2)
            
            If lb1 = 1 And lb2 = 1 Then
                Ensure2DArray = InputVal
            Else
                Dim rIdx As Long, cIdx As Long
                ReDim result(1 To (ub1 - lb1 + 1), 1 To (ub2 - lb2 + 1))
                For rIdx = lb1 To ub1
                    For cIdx = lb2 To ub2
                        result(rIdx - lb1 + 1, cIdx - lb2 + 1) = InputVal(rIdx, cIdx)
                    Next cIdx
                Next rIdx
                Ensure2DArray = result
            End If
        Else
            ' Fallback for higher dimensions: use first cell
            ReDim result(1 To 1, 1 To 1)
            result(1, 1) = InputVal
            Ensure2DArray = result
        End If
    Else
        ' Scalar value
        ReDim result(1 To 1, 1 To 1)
        result(1, 1) = InputVal
        Ensure2DArray = result
    End If

CleanExit:
    Exit Function
ErrHandler:
    Ensure2DArray = CVErr(xlErrValue)
End Function

Private Function GetArrayDims(ByVal arr As Variant) As Long
    On Error Resume Next
    Dim i As Long, dummy As Long
    For i = 1 To 60000
        dummy = LBound(arr, i)
        If Err.Number <> 0 Then
            GetArrayDims = i - 1
            Err.Clear
            Exit Function
        End If
    Next i
    GetArrayDims = 0
End Function

' Attempts to convert a string or value to a numeric double, handling trailing minus, percent, and currency signs.
' Avoids octal or hexadecimal representations like &H.
Public Function TryConvertToNumber(ByVal rawVal As Variant, ByRef outVal As Variant) As Boolean
    On Error GoTo ErrHandler

    TryConvertToNumber = False
    If IsError(rawVal) Then Exit Function
    
    Dim txt As String
    txt = CStr(rawVal)
    txt = Trim$(txt)
    
    If txt = vbNullString Then Exit Function
    If Not HasAsciiDigit(txt) Then Exit Function
    
    ' Exclude hexadecimal/octal syntax which IsNumeric allows but are not standard numeric strings
    If Left$(txt, 2) = "&H" Or Left$(txt, 2) = "&h" Or Left$(txt, 2) = "&O" Or Left$(txt, 2) = "&o" Then
        Exit Function
    End If
    
    ' 1. Check if it's already directly numeric
    If IsNumeric(txt) Then
        On Error Resume Next
        outVal = CDbl(txt)
        If Err.Number = 0 Then
            TryConvertToNumber = True
            Exit Function
        End If
        Err.Clear
        On Error GoTo ErrHandler
    End If
    
    ' 2. Handle Indian currency suffix "/-" before trailing minus check (e.g. "69,927/-")
    If Right$(txt, 2) = "/-" Then
        txt = Left$(txt, Len(txt) - 2)
        txt = Trim$(txt)
    End If

    ' 3. Handle trailing minus sign (e.g. "123.45-" -> "-123.45")
    If Right$(txt, 1) = "-" Then
        txt = "-" & Left$(txt, Len(txt) - 1)
        txt = Trim$(txt)
    End If
    
    ' 4. Handle percent sign (e.g. "45%" -> 0.45)
    Dim isPercent As Boolean
    isPercent = False
    If Right$(txt, 1) = "%" Then
        isPercent = True
        txt = Left$(txt, Len(txt) - 1)
        txt = Trim$(txt)
    End If
    
    ' 5. Remove currency symbols and formatting characters (skip Replace allocations when absent)
    If InStr(1, txt, ChrW$(8377), vbBinaryCompare) > 0 Then txt = Replace(txt, ChrW$(8377), "") ' ₹ (Indian Rupee)
    If InStr(1, txt, "$", vbBinaryCompare) > 0 Then txt = Replace(txt, "$", "")
    If InStr(1, txt, "€", vbBinaryCompare) > 0 Then txt = Replace(txt, "€", "")
    If InStr(1, txt, "£", vbBinaryCompare) > 0 Then txt = Replace(txt, "£", "")
    If InStr(1, txt, "¥", vbBinaryCompare) > 0 Then txt = Replace(txt, "¥", "")
    If InStr(1, txt, ChrW$(160), vbBinaryCompare) > 0 Then txt = Replace(txt, ChrW$(160), "") ' Non-breaking space
    If InStr(1, txt, " ", vbBinaryCompare) > 0 Then txt = Replace(txt, " ", "")

    ' Common rupee/currency suffix (e.g. "69,927 INR")
    If Len(txt) > 3 And LCase$(Right$(txt, 3)) = "inr" Then
        txt = Left$(txt, Len(txt) - 3)
    ElseIf Len(txt) > 3 And LCase$(Right$(txt, 3)) = "rs." Then
        txt = Left$(txt, Len(txt) - 3)
    ElseIf Len(txt) > 2 And LCase$(Right$(txt, 2)) = "rs" Then
        txt = Left$(txt, Len(txt) - 2)
    End If

    ' Common rupee/currency prefixes (e.g. "Rs.69,927.00", "Rs69,927", "INR69,927")
    If Len(txt) > 3 And LCase$(Left$(txt, 3)) = "rs." Then
        txt = Mid$(txt, 4)
    ElseIf Len(txt) > 2 And LCase$(Left$(txt, 2)) = "rs" Then
        txt = Mid$(txt, 3)
    ElseIf Len(txt) > 3 And LCase$(Left$(txt, 3)) = "inr" Then
        txt = Mid$(txt, 4)
    End If
    
    ' Try conversion again after stripping formatting
    If Not IsNumeric(txt) Then
        txt = StripIndianGroupingCommas(txt)
    End If

    If IsNumeric(txt) Then
        On Error Resume Next
        Dim dVal As Double
        dVal = CDbl(txt)
        If Err.Number = 0 Then
            If isPercent Then
                dVal = dVal / 100
            End If
            outVal = dVal
            TryConvertToNumber = True
            Exit Function
        End If
        Err.Clear
        On Error GoTo ErrHandler
    End If

CleanExit:
    Exit Function
ErrHandler:
    TryConvertToNumber = False
End Function

' Normalizes Indian lakh/crore comma grouping (e.g. "12,84,014.61", "1,83,750.00")
' into plain numeric text so VBA IsNumeric/CDbl can parse it regardless of Windows regional settings.
Private Function StripIndianGroupingCommas(ByVal txt As String) As String
    StripIndianGroupingCommas = txt
    If InStr(1, txt, ",") = 0 Then Exit Function

    Dim signPrefix As String
    Dim body As String
    body = txt
    If Left$(body, 1) = "-" Or Left$(body, 1) = "+" Then
        signPrefix = Left$(body, 1)
        body = Mid$(body, 2)
    End If

    Dim dotPos As Long
    dotPos = InStr(1, body, ".")
    Dim intPart As String
    Dim decPart As String
    If dotPos > 0 Then
        If InStr(dotPos + 1, body, ".") > 0 Then Exit Function
        intPart = Left$(body, dotPos - 1)
        decPart = Mid$(body, dotPos + 1)
        If decPart = vbNullString Or Not IsAsciiDigitsOnly(decPart) Then Exit Function
    Else
        intPart = body
    End If

    Dim groups() As String
    groups = Split(intPart, ",")
    If UBound(groups) < 2 Then Exit Function

    If Len(groups(0)) < 1 Or Len(groups(0)) > 3 Or Not IsAsciiDigitsOnly(groups(0)) Then Exit Function
    Dim i As Long
    For i = 1 To UBound(groups) - 1
        If Len(groups(i)) <> 2 Or Not IsAsciiDigitsOnly(groups(i)) Then Exit Function
    Next i
    If Len(groups(UBound(groups))) <> 3 Or Not IsAsciiDigitsOnly(groups(UBound(groups))) Then Exit Function

    Dim cleanInt As String
    cleanInt = Join(groups, vbNullString)
    If dotPos > 0 Then
        StripIndianGroupingCommas = signPrefix & cleanInt & "." & decPart
    Else
        StripIndianGroupingCommas = signPrefix & cleanInt
    End If
End Function

Private Function HasAsciiDigit(ByRef text As String) As Boolean
    Dim i As Long
    Dim chCode As Integer
    For i = 1 To Len(text)
        chCode = AscW(Mid$(text, i, 1))
        If chCode >= 48 And chCode <= 57 Then
            HasAsciiDigit = True
            Exit Function
        End If
    Next i
End Function

Private Function IsAsciiDigitsOnly(ByVal text As String) As Boolean
    If text = vbNullString Then Exit Function
    Dim i As Long
    Dim chCode As Integer
    For i = 1 To Len(text)
        chCode = AscW(Mid$(text, i, 1))
        If chCode < 48 Or chCode > 57 Then Exit Function
    Next i
    IsAsciiDigitsOnly = True
End Function

' Centralized helper to map Excel CVErr values to their string representations.
Public Function GetExcelErrorText(ByVal errVal As Variant) As String
    If Not IsError(errVal) Then
        GetExcelErrorText = CStr(errVal)
        Exit Function
    End If
    
    Select Case errVal
        Case CVErr(xlErrDiv0): GetExcelErrorText = "#DIV/0!"
        Case CVErr(xlErrNull): GetExcelErrorText = "#NULL!"
        Case CVErr(xlErrNA): GetExcelErrorText = "#N/A"
        Case CVErr(xlErrName): GetExcelErrorText = "#NAME?"
        Case CVErr(xlErrNum): GetExcelErrorText = "#NUM!"
        Case CVErr(xlErrRef): GetExcelErrorText = "#REF!"
        Case CVErr(xlErrValue): GetExcelErrorText = "#VALUE!"
        Case Else: GetExcelErrorText = "#ERROR!"
    End Select
End Function
