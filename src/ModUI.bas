Attribute VB_Name = "ModUI"
'===============================================================================
' ModUI - User Interface & Ribbon Integration
'===============================================================================
' Provides toolbar buttons, keyboard shortcuts, and interactive features
' for the vendor cleaning workflow.
'===============================================================================
Option Explicit

'===============================================================================
' SetupToolbar - Creates a custom toolbar with vendor cleaning actions
'   Call this from Workbook_Open or manually to initialize.
'===============================================================================
Public Sub SetupToolbar()
    On Error Resume Next
    ' Remove existing toolbar if present
    Application.CommandBars("VendorCleaner").Delete
    On Error GoTo 0

    Dim cbar As CommandBar
    Set cbar = Application.CommandBars.Add(Name:="VendorCleaner", Position:=msoBarTop, Temporary:=True)

    ' --- Run Full Clean ---
    Dim btnRun As CommandBarButton
    Set btnRun = cbar.Controls.Add(Type:=msoControlButton)
    With btnRun
        .Caption = "Run Vendor Clean"
        .Style = msoButtonCaption
        .OnAction = "RunVendorCleaning"
        .TooltipText = "Match all actuals lines against budget vendors"
    End With

    ' --- Setup Template ---
    Dim btnTemplate As CommandBarButton
    Set btnTemplate = cbar.Controls.Add(Type:=msoControlButton)
    With btnTemplate
        .Caption = "Setup Template"
        .Style = msoButtonCaption
        .OnAction = "SetupTemplateSheets"
        .TooltipText = "Create Actuals, Budget, and Config sheets with headers"
    End With

    ' --- Quick Remap Selected ---
    Dim btnRemap As CommandBarButton
    Set btnRemap = cbar.Controls.Add(Type:=msoControlButton)
    With btnRemap
        .Caption = "Remap Selected"
        .Style = msoButtonCaption
        .OnAction = "RemapSelectedRows"
        .TooltipText = "Manually assign vendor to selected result rows"
    End With

    ' --- Export Results ---
    Dim btnExport As CommandBarButton
    Set btnExport = cbar.Controls.Add(Type:=msoControlButton)
    With btnExport
        .Caption = "Export Results"
        .Style = msoButtonCaption
        .OnAction = "ExportResults"
        .TooltipText = "Export cleaned results to a new workbook"
    End With

    ' --- Refresh Aliases ---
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
' SetupTemplateSheets
'   Creates the required sheets with proper column headers if they don't exist.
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
    End If

    ' --- Config Sheet ---
    Dim wsConfig As Worksheet
    Set wsConfig = GetOrCreateSheet("Config")
    If wsConfig.Cells(1, 11).Value = "" Then
        ' Aliases section (columns K-L)
        wsConfig.Cells(1, 11).Value = "ALIASES"
        wsConfig.Cells(1, 11).Font.Bold = True
        wsConfig.Cells(2, 11).Value = "Alias"
        wsConfig.Cells(2, 12).Value = "Canonical Vendor Name"
        FormatRange wsConfig.Range("K2:L2")

        ' Example aliases
        wsConfig.Cells(3, 11).Value = "MSFT"
        wsConfig.Cells(3, 12).Value = "Microsoft"
        wsConfig.Cells(4, 11).Value = "AWS"
        wsConfig.Cells(4, 12).Value = "Amazon Web Services"
        wsConfig.Cells(5, 11).Value = "GCP"
        wsConfig.Cells(5, 12).Value = "Google Cloud Platform"
        wsConfig.Cells(6, 11).Value = "SFDC"
        wsConfig.Cells(6, 12).Value = "Salesforce"

        ' Overrides section (columns N-P)
        wsConfig.Cells(1, 14).Value = "OVERRIDES"
        wsConfig.Cells(1, 14).Font.Bold = True
        wsConfig.Cells(2, 14).Value = "Account Code"
        wsConfig.Cells(2, 15).Value = "Description Contains"
        wsConfig.Cells(2, 16).Value = "Assign Vendor"
        FormatRange wsConfig.Range("N2:P2")

        ' Example override
        wsConfig.Cells(3, 14).Value = "6100"
        wsConfig.Cells(3, 15).Value = "*"
        wsConfig.Cells(3, 16).Value = "Landlord Corp"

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

        wsConfig.Columns("A:B").AutoFit
        wsConfig.Columns("K:L").AutoFit
        wsConfig.Columns("N:P").AutoFit
    End If

    Application.ScreenUpdating = True
    MsgBox "Template sheets are ready. Populate 'Actuals' and 'Budget' then run the cleaner.", vbInformation
End Sub

'===============================================================================
' RemapSelectedRows
'   Allows user to manually assign a vendor to selected rows in Results.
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
        If r >= 2 Then ' skip header
            ActiveSheet.Cells(r, 11).Value = vendorName     ' Matched Vendor
            ActiveSheet.Cells(r, 13).Value = 1#             ' Confidence = 100%
            ActiveSheet.Cells(r, 13).Interior.Color = RGB(198, 239, 206)
            ActiveSheet.Cells(r, 14).Value = "Manual"       ' Match Method
            ActiveSheet.Cells(r, 15).Value = ""             ' Clear flag
            ActiveSheet.Cells(r, 16).Value = "Manually remapped by user"
        End If
    Next row

    MsgBox rng.Rows.Count & " row(s) remapped to '" & vendorName & "'.", vbInformation
End Sub

'===============================================================================
' ExportResults
'   Copies Results sheet to a new workbook for distribution.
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

    ' Delete the default blank sheet
    Application.DisplayAlerts = False
    If wbNew.Sheets.Count > 1 Then wbNew.Sheets(wbNew.Sheets.Count).Delete
    Application.DisplayAlerts = True

    MsgBox "Results exported to new workbook. Save as desired.", vbInformation
End Sub

'===============================================================================
' RefreshConfig - Placeholder for reloading config without re-running full clean
'===============================================================================
Public Sub RefreshConfig()
    MsgBox "Config refreshed. Alias and override mappings will be used on next run.", vbInformation
End Sub

'===============================================================================
' Helper: Add keyboard shortcut
'===============================================================================
Public Sub SetupShortcuts()
    Application.OnKey "^+v", "RunVendorCleaning"  ' Ctrl+Shift+V
    Application.OnKey "^+t", "SetupTemplateSheets" ' Ctrl+Shift+T
    Application.OnKey "^+r", "RemapSelectedRows"   ' Ctrl+Shift+R
End Sub

Public Sub ClearShortcuts()
    Application.OnKey "^+v"
    Application.OnKey "^+t"
    Application.OnKey "^+r"
End Sub

'===============================================================================
' UI Formatting Helpers
'===============================================================================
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
