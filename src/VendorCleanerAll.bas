Attribute VB_Name = "VendorCleanerAll"
'===============================================================================
' VendorCleanerAll - Consolidated Vendor Cleaning Tool
'===============================================================================
' Single-module version combining all functionality:
'   - Core 6-stage vendor matching engine
'   - Data types and sheet I/O
'   - UI toolbar, shortcuts, template setup
'   - Auto-initialization with sample data on first run
'
' USAGE: Import this single .bas file into any Excel workbook, save as .xlsm,
'        and reopen. The tool auto-initializes via Auto_Open.
'===============================================================================
Option Explicit

' --- Match confidence thresholds ---
Public Const MATCH_EXACT As Double = 1#
Public Const MATCH_HIGH As Double = 0.85
Public Const MATCH_MEDIUM As Double = 0.65
Public Const MATCH_LOW As Double = 0.4
Public Const MATCH_NONE As Double = 0#

' --- Actuals ledger line (one row from the Actuals sheet) ---
Public Type ActualsLine
    RowNum As Long
    PostDate As Date
    AccountCode As String
    CostCenter As String
    Department As String
    Description As String
    VendorRaw As String
    Amount As Double
    Source As String
    Reference As String
End Type

' --- Budget line (one row from the Budget sheet) ---
Public Type BudgetLine
    LineReference As String
    AccountCode As String
    CostCenter As String
    Department As String
    VendorName As String
    Description As String
    Amount As Double
    Category As String
End Type

' --- Result structure for a single match attempt ---
Public Type VendorMatchResult
    MatchedVendor As String
    BudgetLineRef As String
    Confidence As Double
    MatchMethod As String
    FlaggedForReview As Boolean
    Notes As String
End Type

'===============================================================================
' AUTO-OPEN / AUTO-CLOSE
'===============================================================================
' Auto_Open replaces ThisWorkbook.Workbook_Open for standard module usage.
'===============================================================================
Public Sub Auto_Open()
    SetupToolbar
    SetupShortcuts

    If Not SheetExists("Actuals") And Not SheetExists("Budget") Then
        Dim resp As VbMsgBoxResult
        resp = MsgBox( _
            "Welcome to the Vendor Cleaning Tool!" & vbCrLf & vbCrLf & _
            "It looks like this is your first time. Would you like to set up " & _
            "the template sheets with sample data (Actuals, Budget, Config)?" & vbCrLf & vbCrLf & _
            "You can also do this later via the toolbar button.", _
            vbYesNo + vbInformation, "Vendor Cleaner Setup" _
        )
        If resp = vbYes Then
            SetupTemplateSheets
        End If
    End If
End Sub

Public Sub Auto_Close()
    On Error Resume Next
    Application.CommandBars("VendorCleaner").Delete
    ClearShortcuts
    On Error GoTo 0
End Sub

'===============================================================================
' UI: TOOLBAR
'===============================================================================
Public Sub SetupToolbar()
    On Error Resume Next
    Application.CommandBars("VendorCleaner").Delete
    On Error GoTo 0

    Dim cbar As CommandBar
    Set cbar = Application.CommandBars.Add(Name:="VendorCleaner", Position:=msoBarTop, Temporary:=True)

    Dim btnRun As CommandBarButton
    Set btnRun = cbar.Controls.Add(Type:=msoControlButton)
    With btnRun
        .Caption = "Run Vendor Clean"
        .Style = msoButtonCaption
        .OnAction = "RunVendorCleaning"
        .TooltipText = "Match all actuals lines against budget vendors"
    End With

    Dim btnTemplate As CommandBarButton
    Set btnTemplate = cbar.Controls.Add(Type:=msoControlButton)
    With btnTemplate
        .Caption = "Setup Template"
        .Style = msoButtonCaption
        .OnAction = "SetupTemplateSheets"
        .TooltipText = "Create Actuals, Budget, and Config sheets with headers"
    End With

    Dim btnRemap As CommandBarButton
    Set btnRemap = cbar.Controls.Add(Type:=msoControlButton)
    With btnRemap
        .Caption = "Remap Selected"
        .Style = msoButtonCaption
        .OnAction = "RemapSelectedRows"
        .TooltipText = "Manually assign vendor to selected result rows"
    End With

    Dim btnExport As CommandBarButton
    Set btnExport = cbar.Controls.Add(Type:=msoControlButton)
    With btnExport
        .Caption = "Export Results"
        .Style = msoButtonCaption
        .OnAction = "ExportResults"
        .TooltipText = "Export cleaned results to a new workbook"
    End With

    Dim btnRefresh As CommandBarButton
    Set btnRefresh = cbar.Controls.Add(Type:=msoControlButton)
    With btnRefresh
        .Caption = "Refresh Config"
        .Style = msoButtonCaption
        .OnAction = "RefreshConfig"
        .TooltipText = "Reload alias and override mappings from Config sheet"
    End With

    cbar.Visible = True
End Sub

'===============================================================================
' UI: KEYBOARD SHORTCUTS
'===============================================================================
Public Sub SetupShortcuts()
    Application.OnKey "^+v", "RunVendorCleaning"
    Application.OnKey "^+t", "SetupTemplateSheets"
    Application.OnKey "^+r", "RemapSelectedRows"
End Sub

Public Sub ClearShortcuts()
    Application.OnKey "^+v"
    Application.OnKey "^+t"
    Application.OnKey "^+r"
End Sub

'===============================================================================
' UI: TEMPLATE SETUP WITH SAMPLE DATA
'===============================================================================
Public Sub SetupTemplateSheets()
    Application.ScreenUpdating = False

    ' --- Actuals Sheet ---
    Dim wsActuals As Worksheet
    Set wsActuals = GetOrCreateSheet("Actuals")
    If wsActuals.Cells(1, 1).Value = "" Then
        Dim actualsHeaders As Variant
        actualsHeaders = Array("Post Date", "Account Code", "Cost Center", "Department", _
                               "Description", "Vendor", "Amount", "Source", "Reference")
        WriteHeaders wsActuals, actualsHeaders
        FormatHeaderRow wsActuals, 9
        wsActuals.Columns("A").NumberFormat = "mm/dd/yyyy"
        wsActuals.Columns("G").NumberFormat = "#,##0.00"

        ' --- Sample Actuals Data ---
        PopulateSampleActuals wsActuals
    End If

    ' --- Budget Sheet ---
    Dim wsBudget As Worksheet
    Set wsBudget = GetOrCreateSheet("Budget")
    If wsBudget.Cells(1, 1).Value = "" Then
        Dim budgetHeaders As Variant
        budgetHeaders = Array("Line Ref", "Account Code", "Cost Center", "Department", _
                              "Vendor Name", "Description", "Budget Amount", "Category")
        WriteHeaders wsBudget, budgetHeaders
        FormatHeaderRow wsBudget, 8
        wsBudget.Columns("G").NumberFormat = "#,##0.00"

        ' --- Sample Budget Data ---
        PopulateSampleBudget wsBudget
    End If

    ' --- Config Sheet ---
    Dim wsConfig As Worksheet
    Set wsConfig = GetOrCreateSheet("Config")
    If wsConfig.Cells(1, 11).Value = "" Then
        ' Settings section (columns A-B)
        wsConfig.Cells(1, 1).Value = "SETTINGS"
        wsConfig.Cells(1, 1).Font.Bold = True
        wsConfig.Cells(2, 1).Value = "Setting"
        wsConfig.Cells(2, 2).Value = "Value"
        FormatRange wsConfig.Range("A2:B2")
        wsConfig.Cells(3, 1).Value = "Fuzzy Match Threshold"
        wsConfig.Cells(3, 2).Value = 0.4
        wsConfig.Cells(4, 1).Value = "Auto-flag Adjustments"
        wsConfig.Cells(4, 2).Value = "Yes"
        wsConfig.Cells(5, 1).Value = "Amount Tolerance %"
        wsConfig.Cells(5, 2).Value = 0.1

        ' Aliases section (columns K-L)
        wsConfig.Cells(1, 11).Value = "ALIASES"
        wsConfig.Cells(1, 11).Font.Bold = True
        wsConfig.Cells(2, 11).Value = "Alias"
        wsConfig.Cells(2, 12).Value = "Canonical Vendor Name"
        FormatRange wsConfig.Range("K2:L2")
        wsConfig.Cells(3, 11).Value = "MSFT"
        wsConfig.Cells(3, 12).Value = "Microsoft"
        wsConfig.Cells(4, 11).Value = "AWS"
        wsConfig.Cells(4, 12).Value = "Amazon Web Services"
        wsConfig.Cells(5, 11).Value = "GCP"
        wsConfig.Cells(5, 12).Value = "Google Cloud Platform"
        wsConfig.Cells(6, 11).Value = "SFDC"
        wsConfig.Cells(6, 12).Value = "Salesforce"
        wsConfig.Cells(7, 11).Value = "ADP"
        wsConfig.Cells(7, 12).Value = "ADP"

        ' Overrides section (columns N-P)
        wsConfig.Cells(1, 14).Value = "OVERRIDES"
        wsConfig.Cells(1, 14).Font.Bold = True
        wsConfig.Cells(2, 14).Value = "Account Code"
        wsConfig.Cells(2, 15).Value = "Description Contains"
        wsConfig.Cells(2, 16).Value = "Assign Vendor"
        FormatRange wsConfig.Range("N2:P2")
        wsConfig.Cells(3, 14).Value = "6100"
        wsConfig.Cells(3, 15).Value = "*"
        wsConfig.Cells(3, 16).Value = "Landlord Corp"
        wsConfig.Cells(4, 14).Value = "5000"
        wsConfig.Cells(4, 15).Value = "ACCRUAL"
        wsConfig.Cells(4, 16).Value = "Internal Admin"

        wsConfig.Columns("A:B").AutoFit
        wsConfig.Columns("K:L").AutoFit
        wsConfig.Columns("N:P").AutoFit
    End If

    Application.ScreenUpdating = True
    MsgBox "Template sheets are ready with sample data." & vbCrLf & _
           "Review 'Actuals' and 'Budget', then click 'Run Vendor Clean' or press Ctrl+Shift+V.", vbInformation
End Sub

'===============================================================================
' SAMPLE DATA POPULATION
'===============================================================================
Private Sub PopulateSampleActuals(ws As Worksheet)
    ' Row 2
    ws.Cells(2, 1).Value = CDate("01/15/2024")
    ws.Cells(2, 2).Value = "5100"
    ws.Cells(2, 3).Value = "CC100"
    ws.Cells(2, 4).Value = "Engineering"
    ws.Cells(2, 5).Value = "Microsoft Office 365 Annual License"
    ws.Cells(2, 6).Value = "MSFT"
    ws.Cells(2, 7).Value = 45000#
    ws.Cells(2, 8).Value = "AP"
    ws.Cells(2, 9).Value = "PO-2024-001"
    ' Row 3
    ws.Cells(3, 1).Value = CDate("01/20/2024")
    ws.Cells(3, 2).Value = "5200"
    ws.Cells(3, 3).Value = "CC200"
    ws.Cells(3, 4).Value = "Marketing"
    ws.Cells(3, 5).Value = "AWS Hosting Services Q1"
    ws.Cells(3, 6).Value = ""
    ws.Cells(3, 7).Value = 28500#
    ws.Cells(3, 8).Value = "AP"
    ws.Cells(3, 9).Value = "PO-2024-015"
    ' Row 4
    ws.Cells(4, 1).Value = CDate("02/01/2024")
    ws.Cells(4, 2).Value = "5100"
    ws.Cells(4, 3).Value = "CC100"
    ws.Cells(4, 4).Value = "Engineering"
    ws.Cells(4, 5).Value = "SFDC Enterprise Licenses"
    ws.Cells(4, 6).Value = ""
    ws.Cells(4, 7).Value = 62000#
    ws.Cells(4, 8).Value = "AP"
    ws.Cells(4, 9).Value = "PO-2024-022"
    ' Row 5
    ws.Cells(5, 1).Value = CDate("02/15/2024")
    ws.Cells(5, 2).Value = "6100"
    ws.Cells(5, 3).Value = "CC300"
    ws.Cells(5, 4).Value = "Operations"
    ws.Cells(5, 5).Value = "Monthly Office Lease Payment"
    ws.Cells(5, 6).Value = ""
    ws.Cells(5, 7).Value = 15000#
    ws.Cells(5, 8).Value = "MJE"
    ws.Cells(5, 9).Value = "JE-2024-101"
    ' Row 6
    ws.Cells(6, 1).Value = CDate("03/01/2024")
    ws.Cells(6, 2).Value = "5300"
    ws.Cells(6, 3).Value = "CC100"
    ws.Cells(6, 4).Value = "Engineering"
    ws.Cells(6, 5).Value = "ACCRUAL - Cloud hosting services"
    ws.Cells(6, 6).Value = ""
    ws.Cells(6, 7).Value = 12000#
    ws.Cells(6, 8).Value = "AJE"
    ws.Cells(6, 9).Value = "JE-2024-150"
    ' Row 7
    ws.Cells(7, 1).Value = CDate("03/10/2024")
    ws.Cells(7, 2).Value = "5400"
    ws.Cells(7, 3).Value = "CC400"
    ws.Cells(7, 4).Value = "Finance"
    ws.Cells(7, 5).Value = "Deloitte Advisory Services"
    ws.Cells(7, 6).Value = "Deloitte"
    ws.Cells(7, 7).Value = 85000#
    ws.Cells(7, 8).Value = "AP"
    ws.Cells(7, 9).Value = "PO-2024-033"
    ' Row 8
    ws.Cells(8, 1).Value = CDate("03/15/2024")
    ws.Cells(8, 2).Value = "5100"
    ws.Cells(8, 3).Value = "CC200"
    ws.Cells(8, 4).Value = "Marketing"
    ws.Cells(8, 5).Value = "GCP Data Analytics Platform"
    ws.Cells(8, 6).Value = ""
    ws.Cells(8, 7).Value = 34000#
    ws.Cells(8, 8).Value = "AP"
    ws.Cells(8, 9).Value = "PO-2024-041"
    ' Row 9
    ws.Cells(9, 1).Value = CDate("04/01/2024")
    ws.Cells(9, 2).Value = "5500"
    ws.Cells(9, 3).Value = "CC100"
    ws.Cells(9, 4).Value = "Engineering"
    ws.Cells(9, 5).Value = "AMORTIZATION - Prepaid software"
    ws.Cells(9, 6).Value = ""
    ws.Cells(9, 7).Value = 8500#
    ws.Cells(9, 8).Value = "SJE"
    ws.Cells(9, 9).Value = "JE-2024-200"
    ' Row 10
    ws.Cells(10, 1).Value = CDate("04/15/2024")
    ws.Cells(10, 2).Value = "5200"
    ws.Cells(10, 3).Value = "CC300"
    ws.Cells(10, 4).Value = "Operations"
    ws.Cells(10, 5).Value = "RECLASS from 5100 - hosting fees"
    ws.Cells(10, 6).Value = ""
    ws.Cells(10, 7).Value = 5200#
    ws.Cells(10, 8).Value = "RJE"
    ws.Cells(10, 9).Value = "JE-2024-215"
    ' Row 11
    ws.Cells(11, 1).Value = CDate("05/01/2024")
    ws.Cells(11, 2).Value = "5600"
    ws.Cells(11, 3).Value = "CC500"
    ws.Cells(11, 4).Value = "HR"
    ws.Cells(11, 5).Value = "ADP Payroll Processing Fees"
    ws.Cells(11, 6).Value = "ADP"
    ws.Cells(11, 7).Value = 3200#
    ws.Cells(11, 8).Value = "AP"
    ws.Cells(11, 9).Value = "PO-2024-055"
End Sub

Private Sub PopulateSampleBudget(ws As Worksheet)
    ' Row 2
    ws.Cells(2, 1).Value = "BUD-001"
    ws.Cells(2, 2).Value = "5100"
    ws.Cells(2, 3).Value = "CC100"
    ws.Cells(2, 4).Value = "Engineering"
    ws.Cells(2, 5).Value = "Microsoft"
    ws.Cells(2, 6).Value = "Office and productivity software"
    ws.Cells(2, 7).Value = 50000#
    ws.Cells(2, 8).Value = "Software"
    ' Row 3
    ws.Cells(3, 1).Value = "BUD-002"
    ws.Cells(3, 2).Value = "5200"
    ws.Cells(3, 3).Value = "CC200"
    ws.Cells(3, 4).Value = "Marketing"
    ws.Cells(3, 5).Value = "Amazon Web Services"
    ws.Cells(3, 6).Value = "Cloud hosting and infrastructure"
    ws.Cells(3, 7).Value = 120000#
    ws.Cells(3, 8).Value = "Cloud Services"
    ' Row 4
    ws.Cells(4, 1).Value = "BUD-003"
    ws.Cells(4, 2).Value = "5100"
    ws.Cells(4, 3).Value = "CC100"
    ws.Cells(4, 4).Value = "Engineering"
    ws.Cells(4, 5).Value = "Salesforce"
    ws.Cells(4, 6).Value = "CRM platform licenses"
    ws.Cells(4, 7).Value = 65000#
    ws.Cells(4, 8).Value = "Software"
    ' Row 5
    ws.Cells(5, 1).Value = "BUD-004"
    ws.Cells(5, 2).Value = "6100"
    ws.Cells(5, 3).Value = "CC300"
    ws.Cells(5, 4).Value = "Operations"
    ws.Cells(5, 5).Value = "Landlord Corp"
    ws.Cells(5, 6).Value = "Office lease payments"
    ws.Cells(5, 7).Value = 180000#
    ws.Cells(5, 8).Value = "Facilities"
    ' Row 6
    ws.Cells(6, 1).Value = "BUD-005"
    ws.Cells(6, 2).Value = "5300"
    ws.Cells(6, 3).Value = "CC100"
    ws.Cells(6, 4).Value = "Engineering"
    ws.Cells(6, 5).Value = "Amazon Web Services"
    ws.Cells(6, 6).Value = "Cloud hosting overflow"
    ws.Cells(6, 7).Value = 50000#
    ws.Cells(6, 8).Value = "Cloud Services"
    ' Row 7
    ws.Cells(7, 1).Value = "BUD-006"
    ws.Cells(7, 2).Value = "5400"
    ws.Cells(7, 3).Value = "CC400"
    ws.Cells(7, 4).Value = "Finance"
    ws.Cells(7, 5).Value = "Deloitte"
    ws.Cells(7, 6).Value = "Advisory and consulting"
    ws.Cells(7, 7).Value = 100000#
    ws.Cells(7, 8).Value = "Professional Services"
    ' Row 8
    ws.Cells(8, 1).Value = "BUD-007"
    ws.Cells(8, 2).Value = "5100"
    ws.Cells(8, 3).Value = "CC200"
    ws.Cells(8, 4).Value = "Marketing"
    ws.Cells(8, 5).Value = "Google Cloud Platform"
    ws.Cells(8, 6).Value = "Analytics and data platform"
    ws.Cells(8, 7).Value = 40000#
    ws.Cells(8, 8).Value = "Cloud Services"
    ' Row 9
    ws.Cells(9, 1).Value = "BUD-008"
    ws.Cells(9, 2).Value = "5600"
    ws.Cells(9, 3).Value = "CC500"
    ws.Cells(9, 4).Value = "HR"
    ws.Cells(9, 5).Value = "ADP"
    ws.Cells(9, 6).Value = "Payroll processing services"
    ws.Cells(9, 7).Value = 38000#
    ws.Cells(9, 8).Value = "HR Services"
End Sub

'===============================================================================
' UI: REMAP SELECTED ROWS
'===============================================================================
Public Sub RemapSelectedRows()
    If ActiveSheet.Name <> "Results" Then
        MsgBox "Please select rows on the 'Results' sheet first.", vbExclamation
        Exit Sub
    End If

    Dim vendorName As String
    vendorName = InputBox( _
        "Enter the vendor name to assign to selected rows:" & vbCrLf & vbCrLf & _
        "This will update the Matched Vendor column and set confidence to 100% (Manual).", _
        "Remap Vendor" _
    )

    If Len(Trim(vendorName)) = 0 Then Exit Sub

    Dim rng As Range
    Set rng = Selection

    Dim row As Range
    For Each row In rng.Rows
        Dim r As Long
        r = row.row
        If r >= 2 Then
            ActiveSheet.Cells(r, 11).Value = vendorName
            ActiveSheet.Cells(r, 13).Value = 1#
            ActiveSheet.Cells(r, 13).Interior.Color = RGB(198, 239, 206)
            ActiveSheet.Cells(r, 14).Value = "Manual"
            ActiveSheet.Cells(r, 15).Value = ""
            ActiveSheet.Cells(r, 16).Value = "Manually remapped by user"
        End If
    Next row

    MsgBox rng.Rows.Count & " row(s) remapped to '" & vendorName & "'.", vbInformation
End Sub

'===============================================================================
' UI: EXPORT RESULTS
'===============================================================================
Public Sub ExportResults()
    If Not SheetExists("Results") Then
        MsgBox "No Results sheet found. Run the vendor cleaner first.", vbExclamation
        Exit Sub
    End If

    Dim wsResults As Worksheet
    Set wsResults = ThisWorkbook.Sheets("Results")

    Dim wbNew As Workbook
    Set wbNew = Workbooks.Add

    wsResults.Copy Before:=wbNew.Sheets(1)

    Application.DisplayAlerts = False
    If wbNew.Sheets.Count > 1 Then wbNew.Sheets(wbNew.Sheets.Count).Delete
    Application.DisplayAlerts = True

    MsgBox "Results exported to new workbook. Save as desired.", vbInformation
End Sub

'===============================================================================
' UI: REFRESH CONFIG
'===============================================================================
Public Sub RefreshConfig()
    MsgBox "Config refreshed. Alias and override mappings will be used on next run.", vbInformation
End Sub

'===============================================================================
' CORE ENGINE: MAIN ENTRY POINT
'===============================================================================
Public Sub RunVendorCleaning()
    Dim wsActuals As Worksheet
    Dim wsBudget As Worksheet
    Dim wsResults As Worksheet
    Dim wsConfig As Worksheet

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    If Not SheetExists("Actuals") Then
        MsgBox "Missing required sheet: 'Actuals'. Please see the template for expected layout.", vbExclamation
        GoTo Cleanup
    End If
    If Not SheetExists("Budget") Then
        MsgBox "Missing required sheet: 'Budget'. Please see the template for expected layout.", vbExclamation
        GoTo Cleanup
    End If

    Set wsActuals = ThisWorkbook.Sheets("Actuals")
    Set wsBudget = ThisWorkbook.Sheets("Budget")
    Set wsConfig = GetOrCreateSheet("Config")
    Set wsResults = GetOrCreateSheet("Results")

    Dim budgetLines() As BudgetLine
    budgetLines = LoadBudgetLines(wsBudget)

    Dim aliases As Object
    Set aliases = LoadVendorAliases(wsConfig)

    Dim manualOverrides As Object
    Set manualOverrides = LoadManualOverrides(wsConfig)

    InitResultsSheet wsResults

    Dim lastRow As Long
    lastRow = wsActuals.Cells(wsActuals.Rows.Count, "A").End(xlUp).Row

    Dim i As Long
    Dim resultRow As Long
    resultRow = 2

    Dim result As VendorMatchResult
    Dim actualsData As ActualsLine

    For i = 2 To lastRow
        actualsData = ReadActualsLine(wsActuals, i)

        If Len(Trim(actualsData.Description)) = 0 And actualsData.Amount = 0 Then GoTo NextRow

        result = MatchVendor(actualsData, budgetLines, aliases, manualOverrides)

        WriteResultRow wsResults, resultRow, actualsData, result
        resultRow = resultRow + 1

NextRow:
    Next i

    WriteSummaryStats wsResults, resultRow - 2

    MsgBox "Vendor cleaning complete. " & (resultRow - 2) & " lines processed." & vbCrLf & _
           "Review the 'Results' sheet for matches and flagged items.", vbInformation

Cleanup:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Exit Sub

ErrHandler:
    MsgBox "Error in RunVendorCleaning: " & Err.Description, vbCritical
    Resume Cleanup
End Sub

'===============================================================================
' CORE ENGINE: MATCH PIPELINE
'===============================================================================
Public Function MatchVendor( _
    actualsLine As ActualsLine, _
    budgetLines() As BudgetLine, _
    aliases As Object, _
    manualOverrides As Object _
) As VendorMatchResult

    Dim result As VendorMatchResult
    result.Confidence = MATCH_NONE
    result.FlaggedForReview = False

    ' Step 1: Manual overrides (100% confidence)
    If CheckManualOverride(actualsLine, manualOverrides, result) Then
        MatchVendor = result
        Exit Function
    End If

    ' Step 2: Detect adjustment entries
    Dim isAdjustment As Boolean
    isAdjustment = DetectAdjustmentEntry(actualsLine)

    ' Step 3: Exact match (90-100%)
    If CheckExactMatch(actualsLine, budgetLines, result) Then
        If isAdjustment Then
            result.Notes = result.Notes & " [Adjustment entry - verify vendor]"
            result.Confidence = result.Confidence * 0.9
        End If
        MatchVendor = result
        Exit Function
    End If

    ' Step 4: Alias match (65-85%)
    If CheckAliasMatch(actualsLine, budgetLines, aliases, result) Then
        If isAdjustment Then
            result.Notes = result.Notes & " [Adjustment entry - verify vendor]"
            result.Confidence = result.Confidence * 0.85
        End If
        MatchVendor = result
        Exit Function
    End If

    ' Step 5: Account code match (65-75%)
    If CheckAccountCodeMatch(actualsLine, budgetLines, result) Then
        If isAdjustment Then
            result.Confidence = result.Confidence * 0.8
            result.FlaggedForReview = True
            result.Notes = result.Notes & " [Adjustment matched by code only]"
        End If
        MatchVendor = result
        Exit Function
    End If

    ' Step 6: Fuzzy / token match (40-85%)
    If CheckFuzzyMatch(actualsLine, budgetLines, result) Then
        If isAdjustment Then
            result.Confidence = result.Confidence * 0.75
            result.FlaggedForReview = True
        End If
        MatchVendor = result
        Exit Function
    End If

    ' No match
    result.MatchedVendor = ""
    result.BudgetLineRef = ""
    result.Confidence = MATCH_NONE
    result.MatchMethod = "None"
    result.FlaggedForReview = True
    result.Notes = "No match found"
    If isAdjustment Then result.Notes = "Adjustment entry - no match found"

    MatchVendor = result
End Function

'===============================================================================
' ADJUSTMENT DETECTION
'===============================================================================
Public Function DetectAdjustmentEntry(actualsLine As ActualsLine) As Boolean
    Dim desc As String
    desc = UCase(Trim(actualsLine.Description))

    Dim src As String
    src = UCase(Trim(actualsLine.Source))

    Dim adjustmentKeywords As Variant
    adjustmentKeywords = Array( _
        "ACCRUAL", "ACCRUE", "ACCR ", "ACCRD", _
        "AMORT", "AMORTIZ", _
        "RECLASS", "RECLAS", "RECLASSIF", _
        "REVERSAL", "REVERSE", "REV ", _
        "ADJ ", "ADJUST", "ADJUSTMENT", _
        "PROVISION", "PROV ", _
        "PREPAID", "PREPAY", "DEFERRED", _
        "ALLOC", "ALLOCAT", _
        "INTERCO", "INTER-CO", "INTERCOMPANY", _
        "MANUAL", "MAN ADJ", "MAN ENTRY", _
        "JE ", "JOURNAL ENTRY", "JNL", _
        "TRUE-UP", "TRUE UP", "TRUEUP", _
        "WRITE-OFF", "WRITE OFF", "W/O", _
        "CORRECTION", "CORRECT ", _
        "ESTIMATE", "EST ", _
        "CLEARING", "SUSPENSE" _
    )

    Dim kw As Variant
    For Each kw In adjustmentKeywords
        If InStr(1, desc, CStr(kw), vbTextCompare) > 0 Then
            DetectAdjustmentEntry = True
            Exit Function
        End If
    Next kw

    Dim adjustmentSources As Variant
    adjustmentSources = Array("MJE", "AJE", "SJE", "RJE", "MANUAL", "ADJUST", "ALLOC", "RECLASS")

    For Each kw In adjustmentSources
        If InStr(1, src, CStr(kw), vbTextCompare) > 0 Then
            DetectAdjustmentEntry = True
            Exit Function
        End If
    Next kw

    DetectAdjustmentEntry = False
End Function

'===============================================================================
' MATCH STAGE 1: MANUAL OVERRIDES
'===============================================================================
Private Function CheckManualOverride( _
    actualsLine As ActualsLine, _
    overrides As Object, _
    ByRef result As VendorMatchResult _
) As Boolean

    CheckManualOverride = False
    If overrides Is Nothing Then Exit Function
    If overrides.Count = 0 Then Exit Function

    Dim key As String
    key = actualsLine.AccountCode & "|" & UCase(Trim(actualsLine.Description))

    If overrides.Exists(key) Then
        result.MatchedVendor = overrides(key)
        result.BudgetLineRef = "OVERRIDE"
        result.Confidence = MATCH_EXACT
        result.MatchMethod = "Manual"
        result.Notes = "Manual override applied"
        CheckManualOverride = True
        Exit Function
    End If

    key = actualsLine.AccountCode & "|*"
    If overrides.Exists(key) Then
        result.MatchedVendor = overrides(key)
        result.BudgetLineRef = "OVERRIDE"
        result.Confidence = MATCH_HIGH
        result.MatchMethod = "Manual"
        result.Notes = "Manual override by account code"
        CheckManualOverride = True
    End If
End Function

'===============================================================================
' MATCH STAGE 2: EXACT MATCH
'===============================================================================
Private Function CheckExactMatch( _
    actualsLine As ActualsLine, _
    budgetLines() As BudgetLine, _
    ByRef result As VendorMatchResult _
) As Boolean

    CheckExactMatch = False
    Dim desc As String
    desc = UCase(Trim(actualsLine.Description))

    Dim i As Long
    For i = LBound(budgetLines) To UBound(budgetLines)
        Dim budgetVendor As String
        budgetVendor = UCase(Trim(budgetLines(i).VendorName))

        If Len(budgetVendor) > 0 Then
            If desc = budgetVendor Then
                result.MatchedVendor = budgetLines(i).VendorName
                result.BudgetLineRef = budgetLines(i).LineReference
                result.Confidence = MATCH_EXACT
                result.MatchMethod = "Exact"
                result.Notes = "Exact description match"
                CheckExactMatch = True
                Exit Function
            End If

            If InStr(1, desc, budgetVendor, vbTextCompare) > 0 Then
                result.MatchedVendor = budgetLines(i).VendorName
                result.BudgetLineRef = budgetLines(i).LineReference
                result.Confidence = 0.95
                result.MatchMethod = "Exact"
                result.Notes = "Description contains budget vendor name"
                CheckExactMatch = True
                Exit Function
            End If

            If InStr(1, budgetVendor, desc, vbTextCompare) > 0 And Len(desc) > 5 Then
                result.MatchedVendor = budgetLines(i).VendorName
                result.BudgetLineRef = budgetLines(i).LineReference
                result.Confidence = 0.9
                result.MatchMethod = "Exact"
                result.Notes = "Budget vendor contains actuals description"
                CheckExactMatch = True
                Exit Function
            End If
        End If
    Next i
End Function

'===============================================================================
' MATCH STAGE 3: ALIAS MATCH
'===============================================================================
Private Function CheckAliasMatch( _
    actualsLine As ActualsLine, _
    budgetLines() As BudgetLine, _
    aliases As Object, _
    ByRef result As VendorMatchResult _
) As Boolean

    CheckAliasMatch = False
    If aliases Is Nothing Then Exit Function
    If aliases.Count = 0 Then Exit Function

    Dim desc As String
    desc = UCase(Trim(actualsLine.Description))

    Dim key As Variant
    For Each key In aliases.Keys
        If InStr(1, desc, CStr(key), vbTextCompare) > 0 Then
            Dim canonicalName As String
            canonicalName = CStr(aliases(key))

            Dim i As Long
            For i = LBound(budgetLines) To UBound(budgetLines)
                If StrComp(UCase(Trim(budgetLines(i).VendorName)), UCase(canonicalName), vbTextCompare) = 0 Then
                    result.MatchedVendor = budgetLines(i).VendorName
                    result.BudgetLineRef = budgetLines(i).LineReference
                    result.Confidence = MATCH_HIGH
                    result.MatchMethod = "Alias"
                    result.Notes = "Matched via alias: '" & CStr(key) & "' -> '" & canonicalName & "'"
                    CheckAliasMatch = True
                    Exit Function
                End If
            Next i

            result.MatchedVendor = canonicalName
            result.BudgetLineRef = ""
            result.Confidence = MATCH_MEDIUM
            result.MatchMethod = "Alias"
            result.Notes = "Alias matched but no corresponding budget line"
            result.FlaggedForReview = True
            CheckAliasMatch = True
            Exit Function
        End If
    Next key
End Function

'===============================================================================
' MATCH STAGE 4: ACCOUNT CODE MATCH
'===============================================================================
Private Function CheckAccountCodeMatch( _
    actualsLine As ActualsLine, _
    budgetLines() As BudgetLine, _
    ByRef result As VendorMatchResult _
) As Boolean

    CheckAccountCodeMatch = False
    If Len(Trim(actualsLine.AccountCode)) = 0 Then Exit Function

    Dim candidates() As Long
    Dim candidateCount As Long
    candidateCount = 0
    ReDim candidates(0 To UBound(budgetLines))

    Dim i As Long
    For i = LBound(budgetLines) To UBound(budgetLines)
        If StrComp(Trim(actualsLine.AccountCode), Trim(budgetLines(i).AccountCode), vbTextCompare) = 0 Then
            If Len(Trim(actualsLine.CostCenter)) > 0 And Len(Trim(budgetLines(i).CostCenter)) > 0 Then
                If StrComp(Trim(actualsLine.CostCenter), Trim(budgetLines(i).CostCenter), vbTextCompare) = 0 Then
                    candidates(candidateCount) = i
                    candidateCount = candidateCount + 1
                End If
            Else
                candidates(candidateCount) = i
                candidateCount = candidateCount + 1
            End If
        End If
    Next i

    If candidateCount = 0 Then Exit Function

    If candidateCount = 1 Then
        Dim idx As Long
        idx = candidates(0)
        result.MatchedVendor = budgetLines(idx).VendorName
        result.BudgetLineRef = budgetLines(idx).LineReference
        result.Confidence = MATCH_MEDIUM + 0.1
        result.MatchMethod = "AccountCode"
        result.Notes = "Single budget line match on account " & actualsLine.AccountCode
        CheckAccountCodeMatch = True
    Else
        Dim bestIdx As Long
        bestIdx = FindClosestByAmount(actualsLine.Amount, budgetLines, candidates, candidateCount)
        result.MatchedVendor = budgetLines(bestIdx).VendorName
        result.BudgetLineRef = budgetLines(bestIdx).LineReference
        result.Confidence = MATCH_MEDIUM
        result.MatchMethod = "AccountCode"
        result.FlaggedForReview = True
        result.Notes = candidateCount & " budget lines share account " & actualsLine.AccountCode & "; best amount match selected"
        CheckAccountCodeMatch = True
    End If
End Function

'===============================================================================
' MATCH STAGE 5: FUZZY / TOKEN MATCH
'===============================================================================
Private Function CheckFuzzyMatch( _
    actualsLine As ActualsLine, _
    budgetLines() As BudgetLine, _
    ByRef result As VendorMatchResult _
) As Boolean

    CheckFuzzyMatch = False

    Dim desc As String
    desc = CleanDescription(actualsLine.Description)
    If Len(desc) < 3 Then Exit Function

    Dim descTokens() As String
    descTokens = TokenizeString(desc)
    If UBound(descTokens) < 0 Then Exit Function

    Dim bestScore As Double
    Dim bestIdx As Long
    bestScore = 0
    bestIdx = -1

    Dim i As Long
    For i = LBound(budgetLines) To UBound(budgetLines)
        If Len(Trim(budgetLines(i).VendorName)) > 0 Then
            Dim vendorTokens() As String
            vendorTokens = TokenizeString(CleanDescription(budgetLines(i).VendorName))

            Dim score As Double
            score = TokenSimilarity(descTokens, vendorTokens)

            If Len(actualsLine.AccountCode) > 0 And _
               StrComp(Trim(actualsLine.AccountCode), Trim(budgetLines(i).AccountCode), vbTextCompare) = 0 Then
                score = score + 0.15
            End If

            If score > bestScore Then
                bestScore = score
                bestIdx = i
            End If
        End If
    Next i

    If bestScore >= MATCH_LOW And bestIdx >= 0 Then
        result.MatchedVendor = budgetLines(bestIdx).VendorName
        result.BudgetLineRef = budgetLines(bestIdx).LineReference
        result.Confidence = WorksheetFunction.Min(bestScore, MATCH_HIGH)
        result.MatchMethod = "Fuzzy"
        result.FlaggedForReview = (bestScore < MATCH_MEDIUM)
        result.Notes = "Token similarity score: " & Format(bestScore, "0.00")
        CheckFuzzyMatch = True
    End If
End Function

'===============================================================================
' DATA I/O: READ ACTUALS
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
' DATA I/O: LOAD BUDGET LINES
'===============================================================================
Public Function LoadBudgetLines(ws As Worksheet) As BudgetLine()
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    If lastRow < 2 Then
        Dim emptyArr(0 To 0) As BudgetLine
        LoadBudgetLines = emptyArr
        Exit Function
    End If

    Dim lines() As BudgetLine
    ReDim lines(0 To lastRow - 2)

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
' DATA I/O: LOAD VENDOR ALIASES
'===============================================================================
Public Function LoadVendorAliases(wsConfig As Worksheet) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    Dim startRow As Long
    startRow = FindSectionStart(wsConfig, "K", "ALIASES")
    If startRow = 0 Then
        Set LoadVendorAliases = dict
        Exit Function
    End If

    Dim i As Long
    i = startRow + 1
    Do While Len(Trim(CStr(wsConfig.Cells(i, 11).Value))) > 0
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
' DATA I/O: LOAD MANUAL OVERRIDES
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
    Do While Len(Trim(CStr(wsConfig.Cells(i, 14).Value))) > 0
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
' DATA I/O: RESULTS SHEET INIT & WRITE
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

    With ws.Range("A1:P1")
        .Font.Bold = True
        .Interior.Color = RGB(68, 84, 106)
        .Font.Color = RGB(255, 255, 255)
    End With

    ws.Columns("A:P").AutoFit
End Sub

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

    Select Case result.Confidence
        Case Is >= MATCH_HIGH
            ws.Cells(rowNum, 13).Interior.Color = RGB(198, 239, 206)
        Case Is >= MATCH_MEDIUM
            ws.Cells(rowNum, 13).Interior.Color = RGB(255, 235, 156)
        Case Is >= MATCH_LOW
            ws.Cells(rowNum, 13).Interior.Color = RGB(255, 199, 142)
        Case Else
            ws.Cells(rowNum, 13).Interior.Color = RGB(255, 170, 170)
    End Select
End Sub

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
' UTILITY: FUZZY MATCHING HELPERS
'===============================================================================
Private Function CleanDescription(raw As String) As String
    Dim s As String
    s = UCase(Trim(raw))

    Dim noise As Variant
    noise = Array("INV ", "INV#", "INVOICE ", "PO ", "PO#", "PAYMENT ", "PMT ", _
                  "CHECK ", "CHK ", "ACH ", "WIRE ", "EFT ", "CREDIT ", "DEBIT ", _
                  "REF ", "REF#", "TRANS ", "XFER ")

    Dim n As Variant
    For Each n In noise
        s = Replace(s, CStr(n), " ")
    Next n

    Dim result As String
    Dim ch As String
    Dim digitRun As Long
    Dim j As Long
    digitRun = 0
    result = ""

    For j = 1 To Len(s)
        ch = Mid(s, j, 1)
        If ch >= "0" And ch <= "9" Then
            digitRun = digitRun + 1
        Else
            If digitRun < 5 Then
                If digitRun > 0 Then result = result & Mid(s, j - digitRun, digitRun)
            End If
            digitRun = 0
            result = result & ch
        End If
    Next j

    Do While InStr(result, "  ") > 0
        result = Replace(result, "  ", " ")
    Loop

    CleanDescription = Trim(result)
End Function

Private Function TokenizeString(s As String) As String()
    Dim tokens() As String
    If Len(Trim(s)) = 0 Then
        TokenizeString = Split("", " ")
        Exit Function
    End If

    tokens = Split(Trim(s), " ")

    Dim filtered() As String
    ReDim filtered(UBound(tokens))
    Dim count As Long
    count = 0

    Dim i As Long
    For i = LBound(tokens) To UBound(tokens)
        If Len(tokens(i)) > 2 Then
            filtered(count) = tokens(i)
            count = count + 1
        End If
    Next i

    If count = 0 Then
        TokenizeString = Split("", " ")
    Else
        ReDim Preserve filtered(count - 1)
        TokenizeString = filtered
    End If
End Function

Private Function TokenSimilarity(tokens1() As String, tokens2() As String) As Double
    If UBound(tokens1) < 0 Or UBound(tokens2) < 0 Then
        TokenSimilarity = 0
        Exit Function
    End If

    Dim matchCount As Double
    matchCount = 0

    Dim i As Long, j As Long
    For i = LBound(tokens1) To UBound(tokens1)
        For j = LBound(tokens2) To UBound(tokens2)
            If StrComp(tokens1(i), tokens2(j), vbTextCompare) = 0 Then
                matchCount = matchCount + 1
                Exit For
            ElseIf Len(tokens1(i)) >= 4 And Len(tokens2(j)) >= 4 Then
                If Left(tokens1(i), 4) = Left(tokens2(j), 4) Then
                    matchCount = matchCount + 0.6
                    Exit For
                End If
            End If
        Next j
    Next i

    Dim totalUnique As Double
    totalUnique = (UBound(tokens1) - LBound(tokens1) + 1) + (UBound(tokens2) - LBound(tokens2) + 1) - matchCount

    If totalUnique > 0 Then
        TokenSimilarity = matchCount / totalUnique
    Else
        TokenSimilarity = 0
    End If
End Function

Private Function FindClosestByAmount( _
    targetAmount As Double, _
    budgetLines() As BudgetLine, _
    candidates() As Long, _
    candidateCount As Long _
) As Long

    Dim bestIdx As Long
    Dim bestDiff As Double
    bestDiff = 1E+15
    bestIdx = candidates(0)

    Dim i As Long
    For i = 0 To candidateCount - 1
        Dim diff As Double
        diff = Abs(targetAmount - budgetLines(candidates(i)).Amount)
        If diff < bestDiff Then
            bestDiff = diff
            bestIdx = candidates(i)
        End If
    Next i

    FindClosestByAmount = bestIdx
End Function

'===============================================================================
' UTILITY: SHEET & FORMATTING HELPERS
'===============================================================================
Private Function SheetExists(sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(sheetName)
    SheetExists = (Not ws Is Nothing)
    On Error GoTo 0
End Function

Private Function GetOrCreateSheet(sheetName As String) As Worksheet
    If SheetExists(sheetName) Then
        Set GetOrCreateSheet = ThisWorkbook.Sheets(sheetName)
    Else
        Set GetOrCreateSheet = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        GetOrCreateSheet.Name = sheetName
    End If
End Function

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

Private Sub WriteHeaders(ws As Worksheet, headers As Variant)
    Dim j As Long
    For j = LBound(headers) To UBound(headers)
        ws.Cells(1, j + 1).Value = headers(j)
    Next j
End Sub

Private Sub FormatHeaderRow(ws As Worksheet, colCount As Long)
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, colCount))
        .Font.Bold = True
        .Interior.Color = RGB(68, 84, 106)
        .Font.Color = RGB(255, 255, 255)
        .AutoFilter
    End With
    ws.Columns("A:" & Chr(64 + colCount)).AutoFit
End Sub

Private Sub FormatRange(rng As Range)
    With rng
        .Font.Bold = True
        .Interior.Color = RGB(217, 225, 242)
    End With
End Sub
