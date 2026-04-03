Attribute VB_Name = "ModDataTypes"
'===============================================================================
' ModDataTypes - Data Structures & Sheet I/O
'===============================================================================
' Defines the core data types and handles reading/writing between VBA and
' the Excel sheet layout.
'===============================================================================
Option Explicit

' --- Actuals ledger line (one row from the Actuals sheet) ---
Public Type ActualsLine
    RowNum As Long
    PostDate As Date
    AccountCode As String
    CostCenter As String
    Department As String
    Description As String
    VendorRaw As String       ' Original vendor field if present
    Amount As Double
    Source As String           ' Journal source code (AP, MJE, etc.)
    Reference As String       ' PO/Invoice reference
End Type

' --- Budget string line (one row from the Budget sheet) ---
Public Type BudgetLine
    LineReference As String   ' Unique budget line ID
    AccountCode As String
    CostCenter As String
    Department As String
    VendorName As String
    Description As String
    Amount As Double          ' Annual or periodic budget amount
    Category As String        ' e.g., "Software", "Professional Services"
End Type

'===============================================================================
' ReadActualsLine - Parse one row from the Actuals sheet
'===============================================================================
' Expected Actuals column layout:
'   A: Post Date
'   B: Account Code
'   C: Cost Center
'   D: Department
'   E: Description / Memo
'   F: Vendor (raw, may be blank)
'   G: Amount
'   H: Source / Journal Type
'   I: Reference / PO#
'===============================================================================
Public Function ReadActualsLine(ws As Worksheet, rowNum As Long) As ActualsLine
    Dim al As ActualsLine

    al.RowNum = rowNum

    On Error Resume Next
    al.PostDate = CDate(ws.Cells(rowNum, 1).Value)
    On Error GoTo 0

    al.AccountCode = Trim(CStr(ws.Cells(rowNum, 2).Value))
    al.CostCenter = Trim(CStr(ws.Cells(rowNum, 3).Value))
    al.Department = Trim(CStr(ws.Cells(rowNum, 4).Value))
    al.Description = Trim(CStr(ws.Cells(rowNum, 5).Value))
    al.VendorRaw = Trim(CStr(ws.Cells(rowNum, 6).Value))

    On Error Resume Next
    al.Amount = CDbl(ws.Cells(rowNum, 7).Value)
    On Error GoTo 0

    al.Source = Trim(CStr(ws.Cells(rowNum, 8).Value))
    al.Reference = Trim(CStr(ws.Cells(rowNum, 9).Value))

    ReadActualsLine = al
End Function

'===============================================================================
' LoadBudgetLines - Read all budget data into an array
'===============================================================================
' Expected Budget column layout:
'   A: Line Reference / ID
'   B: Account Code
'   C: Cost Center
'   D: Department
'   E: Vendor Name
'   F: Description / Detail
'   G: Budget Amount
'   H: Category
'===============================================================================
Public Function LoadBudgetLines(ws As Worksheet) As BudgetLine()
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    If lastRow < 2 Then
        Dim empty(0 To 0) As BudgetLine
        LoadBudgetLines = empty
        Exit Function
    End If

    Dim lines() As BudgetLine
    ReDim lines(0 To lastRow - 2) ' zero-based, skip header

    Dim i As Long
    For i = 2 To lastRow
        lines(i - 2).LineReference = Trim(CStr(ws.Cells(i, 1).Value))
        lines(i - 2).AccountCode = Trim(CStr(ws.Cells(i, 2).Value))
        lines(i - 2).CostCenter = Trim(CStr(ws.Cells(i, 3).Value))
        lines(i - 2).Department = Trim(CStr(ws.Cells(i, 4).Value))
        lines(i - 2).VendorName = Trim(CStr(ws.Cells(i, 5).Value))
        lines(i - 2).Description = Trim(CStr(ws.Cells(i, 6).Value))

        On Error Resume Next
        lines(i - 2).Amount = CDbl(ws.Cells(i, 7).Value)
        On Error GoTo 0

        lines(i - 2).Category = Trim(CStr(ws.Cells(i, 8).Value))
    Next i

    LoadBudgetLines = lines
End Function

'===============================================================================
' LoadVendorAliases - Read alias mappings from Config sheet
'===============================================================================
' Config sheet "Aliases" section expected at columns K:L
'   K: Alias (e.g., "MSFT", "AWS")
'   L: Canonical Vendor Name (e.g., "Microsoft", "Amazon Web Services")
'===============================================================================
Public Function LoadVendorAliases(wsConfig As Worksheet) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    ' Find the "ALIASES" header in column K
    Dim startRow As Long
    startRow = FindSectionStart(wsConfig, "K", "ALIASES")
    If startRow = 0 Then
        Set LoadVendorAliases = dict
        Exit Function
    End If

    Dim i As Long
    i = startRow + 1
    Do While Len(Trim(CStr(wsConfig.Cells(i, 11).Value))) > 0 ' Col K = 11
        Dim aliasKey As String
        Dim canonicalVal As String
        aliasKey = UCase(Trim(CStr(wsConfig.Cells(i, 11).Value)))
        canonicalVal = Trim(CStr(wsConfig.Cells(i, 12).Value))

        If Len(aliasKey) > 0 And Len(canonicalVal) > 0 Then
            If Not dict.Exists(aliasKey) Then
                dict.Add aliasKey, canonicalVal
            End If
        End If
        i = i + 1
    Loop

    Set LoadVendorAliases = dict
End Function

'===============================================================================
' LoadManualOverrides - Read override rules from Config sheet
'===============================================================================
' Config sheet "Overrides" section expected at columns N:P
'   N: Account Code (or * for any)
'   O: Description Contains (or * for any)
'   P: Assign Vendor Name
'===============================================================================
Public Function LoadManualOverrides(wsConfig As Worksheet) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    Dim startRow As Long
    startRow = FindSectionStart(wsConfig, "N", "OVERRIDES")
    If startRow = 0 Then
        Set LoadManualOverrides = dict
        Exit Function
    End If

    Dim i As Long
    i = startRow + 1
    Do While Len(Trim(CStr(wsConfig.Cells(i, 14).Value))) > 0 ' Col N = 14
        Dim acctCode As String
        Dim descContains As String
        Dim vendorAssign As String

        acctCode = Trim(CStr(wsConfig.Cells(i, 14).Value))
        descContains = UCase(Trim(CStr(wsConfig.Cells(i, 15).Value)))
        vendorAssign = Trim(CStr(wsConfig.Cells(i, 16).Value))

        If Len(vendorAssign) > 0 Then
            Dim key As String
            key = acctCode & "|" & descContains
            If Not dict.Exists(key) Then
                dict.Add key, vendorAssign
            End If
        End If
        i = i + 1
    Loop

    Set LoadManualOverrides = dict
End Function

'===============================================================================
' InitResultsSheet - Set up the Results sheet header row
'===============================================================================
Public Sub InitResultsSheet(ws As Worksheet)
    ws.Cells.Clear

    Dim headers As Variant
    headers = Array( _
        "Row#", "Post Date", "Account Code", "Cost Center", "Department", _
        "Original Description", "Original Vendor", "Amount", "Source", "Reference", _
        "Matched Vendor", "Budget Line Ref", "Confidence", "Match Method", _
        "Flagged", "Notes" _
    )

    Dim j As Long
    For j = LBound(headers) To UBound(headers)
        ws.Cells(1, j + 1).Value = headers(j)
    Next j

    ' Format header
    With ws.Range("A1:P1")
        .Font.Bold = True
        .Interior.Color = RGB(68, 84, 106)
        .Font.Color = RGB(255, 255, 255)
    End With

    ws.Columns("A:P").AutoFit
End Sub

'===============================================================================
' WriteResultRow - Output one matched result
'===============================================================================
Public Sub WriteResultRow( _
    ws As Worksheet, _
    rowNum As Long, _
    actualsLine As ActualsLine, _
    result As VendorMatchResult _
)
    ws.Cells(rowNum, 1).Value = actualsLine.RowNum
    ws.Cells(rowNum, 2).Value = actualsLine.PostDate
    ws.Cells(rowNum, 3).Value = actualsLine.AccountCode
    ws.Cells(rowNum, 4).Value = actualsLine.CostCenter
    ws.Cells(rowNum, 5).Value = actualsLine.Department
    ws.Cells(rowNum, 6).Value = actualsLine.Description
    ws.Cells(rowNum, 7).Value = actualsLine.VendorRaw
    ws.Cells(rowNum, 8).Value = actualsLine.Amount
    ws.Cells(rowNum, 8).NumberFormat = "#,##0.00"
    ws.Cells(rowNum, 9).Value = actualsLine.Source
    ws.Cells(rowNum, 10).Value = actualsLine.Reference

    ws.Cells(rowNum, 11).Value = result.MatchedVendor
    ws.Cells(rowNum, 12).Value = result.BudgetLineRef
    ws.Cells(rowNum, 13).Value = result.Confidence
    ws.Cells(rowNum, 13).NumberFormat = "0%"
    ws.Cells(rowNum, 14).Value = result.MatchMethod

    If result.FlaggedForReview Then
        ws.Cells(rowNum, 15).Value = "REVIEW"
        ws.Cells(rowNum, 15).Font.Color = RGB(192, 0, 0)
    Else
        ws.Cells(rowNum, 15).Value = ""
    End If

    ws.Cells(rowNum, 16).Value = result.Notes

    ' Color-code confidence
    Select Case result.Confidence
        Case Is >= MATCH_HIGH
            ws.Cells(rowNum, 13).Interior.Color = RGB(198, 239, 206) ' green
        Case Is >= MATCH_MEDIUM
            ws.Cells(rowNum, 13).Interior.Color = RGB(255, 235, 156) ' yellow
        Case Is >= MATCH_LOW
            ws.Cells(rowNum, 13).Interior.Color = RGB(255, 199, 142) ' orange
        Case Else
            ws.Cells(rowNum, 13).Interior.Color = RGB(255, 170, 170) ' red
    End Select
End Sub

'===============================================================================
' WriteSummaryStats - Append summary block below results
'===============================================================================
Public Sub WriteSummaryStats(ws As Worksheet, totalLines As Long)
    Dim summaryRow As Long
    summaryRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row + 3

    ws.Cells(summaryRow, 1).Value = "=== MATCHING SUMMARY ==="
    ws.Cells(summaryRow, 1).Font.Bold = True

    ws.Cells(summaryRow + 1, 1).Value = "Total Lines Processed:"
    ws.Cells(summaryRow + 1, 2).Value = totalLines

    ws.Cells(summaryRow + 2, 1).Value = "High Confidence (>=85%):"
    ws.Cells(summaryRow + 2, 2).Formula = "=COUNTIF(M2:M" & (totalLines + 1) & ","">=0.85"")"

    ws.Cells(summaryRow + 3, 1).Value = "Medium Confidence (65-84%):"
    ws.Cells(summaryRow + 3, 2).Formula = "=COUNTIFS(M2:M" & (totalLines + 1) & ","">=0.65"",M2:M" & (totalLines + 1) & ",""<0.85"")"

    ws.Cells(summaryRow + 4, 1).Value = "Low Confidence (<65%):"
    ws.Cells(summaryRow + 4, 2).Formula = "=COUNTIF(M2:M" & (totalLines + 1) & ",""<0.65"")"

    ws.Cells(summaryRow + 5, 1).Value = "Unmatched:"
    ws.Cells(summaryRow + 5, 2).Formula = "=COUNTIF(M2:M" & (totalLines + 1) & ",0)"

    ws.Cells(summaryRow + 6, 1).Value = "Flagged for Review:"
    ws.Cells(summaryRow + 6, 2).Formula = "=COUNTIF(O2:O" & (totalLines + 1) & ",""REVIEW"")"

    ws.Range(ws.Cells(summaryRow, 1), ws.Cells(summaryRow + 6, 2)).Columns.AutoFit
End Sub

'===============================================================================
' Helper: Find section header row in Config sheet
'===============================================================================
Private Function FindSectionStart(ws As Worksheet, col As String, sectionName As String) As Long
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, col).End(xlUp).Row

    Dim i As Long
    For i = 1 To lastRow
        If UCase(Trim(CStr(ws.Cells(i, ws.Range(col & "1").Column).Value))) = UCase(sectionName) Then
            FindSectionStart = i
            Exit Function
        End If
    Next i

    FindSectionStart = 0
End Function
