Attribute VB_Name = "ModVendorCleaner"
'===============================================================================
' ModVendorCleaner - Core Vendor Matching Engine
'===============================================================================
' Compares actual GL ledger lines against budget strings to identify vendor
' associations. Handles accruals, amortization, and manual adjustment entries
' that often lack clean vendor details.
'===============================================================================
Option Explicit

' --- Match confidence thresholds ---
Public Const MATCH_EXACT As Double = 1#
Public Const MATCH_HIGH As Double = 0.85
Public Const MATCH_MEDIUM As Double = 0.65
Public Const MATCH_LOW As Double = 0.4
Public Const MATCH_NONE As Double = 0#

' --- Result structure for a single match attempt ---
Public Type VendorMatchResult
    MatchedVendor As String
    BudgetLineRef As String
    Confidence As Double
    MatchMethod As String      ' "Exact", "Alias", "Fuzzy", "AccountCode", "Manual"
    FlaggedForReview As Boolean
    Notes As String
End Type

'===============================================================================
' RunVendorCleaning
'   Main entry point. Reads the Actuals and Budget sheets, runs the matching
'   pipeline, and writes results to the Results sheet.
'===============================================================================
Public Sub RunVendorCleaning()
    Dim wsActuals As Worksheet
    Dim wsBudget As Worksheet
    Dim wsResults As Worksheet
    Dim wsConfig As Worksheet

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ' --- Validate required sheets exist ---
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

    ' --- Load reference data ---
    Dim budgetLines() As BudgetLine
    budgetLines = LoadBudgetLines(wsBudget)

    Dim aliases As Object ' Scripting.Dictionary
    Set aliases = LoadVendorAliases(wsConfig)

    Dim manualOverrides As Object
    Set manualOverrides = LoadManualOverrides(wsConfig)

    ' --- Prepare results sheet ---
    InitResultsSheet wsResults

    ' --- Process each actual ledger line ---
    Dim lastRow As Long
    lastRow = wsActuals.Cells(wsActuals.Rows.Count, "A").End(xlUp).Row

    Dim i As Long
    Dim resultRow As Long
    resultRow = 2 ' row 1 is header

    Dim result As VendorMatchResult
    Dim actualsData As ActualsLine

    For i = 2 To lastRow  ' skip header row
        actualsData = ReadActualsLine(wsActuals, i)

        ' Skip blank rows
        If Len(Trim(actualsData.Description)) = 0 And actualsData.Amount = 0 Then GoTo NextRow

        ' --- Matching pipeline (ordered by confidence) ---
        result = MatchVendor(actualsData, budgetLines, aliases, manualOverrides)

        ' --- Write result ---
        WriteResultRow wsResults, resultRow, actualsData, result
        resultRow = resultRow + 1

NextRow:
    Next i

    ' --- Summary statistics ---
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
' MatchVendor
'   Runs the full matching pipeline against a single actuals line.
'   Pipeline order: Manual Override -> Exact -> Alias -> Account Code -> Fuzzy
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

    ' --- Step 1: Check manual overrides first ---
    If CheckManualOverride(actualsLine, manualOverrides, result) Then
        MatchVendor = result
        Exit Function
    End If

    ' --- Step 2: Detect if this is an adjustment entry ---
    Dim isAdjustment As Boolean
    isAdjustment = DetectAdjustmentEntry(actualsLine)

    ' --- Step 3: Exact description match against budget vendor names ---
    If CheckExactMatch(actualsLine, budgetLines, result) Then
        If isAdjustment Then
            result.Notes = result.Notes & " [Adjustment entry - verify vendor]"
            result.Confidence = result.Confidence * 0.9  ' slight penalty
        End If
        MatchVendor = result
        Exit Function
    End If

    ' --- Step 4: Alias / mapped relationship lookup ---
    If CheckAliasMatch(actualsLine, budgetLines, aliases, result) Then
        If isAdjustment Then
            result.Notes = result.Notes & " [Adjustment entry - verify vendor]"
            result.Confidence = result.Confidence * 0.85
        End If
        MatchVendor = result
        Exit Function
    End If

    ' --- Step 5: Account code / cost center matching ---
    If CheckAccountCodeMatch(actualsLine, budgetLines, result) Then
        If isAdjustment Then
            result.Confidence = result.Confidence * 0.8
            result.FlaggedForReview = True
            result.Notes = result.Notes & " [Adjustment matched by code only]"
        End If
        MatchVendor = result
        Exit Function
    End If

    ' --- Step 6: Fuzzy / token-based matching ---
    If CheckFuzzyMatch(actualsLine, budgetLines, result) Then
        If isAdjustment Then
            result.Confidence = result.Confidence * 0.75
            result.FlaggedForReview = True
        End If
        MatchVendor = result
        Exit Function
    End If

    ' --- No match found ---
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
' DetectAdjustmentEntry
'   Identifies accruals, amortization, reclasses, and other manual entries
'   that commonly lack vendor detail.
'===============================================================================
Public Function DetectAdjustmentEntry(actualsLine As ActualsLine) As Boolean
    Dim desc As String
    desc = UCase(Trim(actualsLine.Description))

    Dim src As String
    src = UCase(Trim(actualsLine.Source))

    ' --- Common adjustment indicators in description ---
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

    ' --- Common adjustment source codes ---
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
' CheckManualOverride
'   Looks up the actuals line in the manual override dictionary.
'   Overrides are keyed by a composite of account + description substring.
'===============================================================================
Private Function CheckManualOverride( _
    actualsLine As ActualsLine, _
    overrides As Object, _
    ByRef result As VendorMatchResult _
) As Boolean

    CheckManualOverride = False
    If overrides Is Nothing Then Exit Function
    If overrides.Count = 0 Then Exit Function

    ' Try exact key: AccountCode|Description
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

    ' Try account-only key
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
' CheckExactMatch
'   Direct string comparison of vendor name in actuals description against
'   budget line vendor names.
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
            ' Exact match
            If desc = budgetVendor Then
                result.MatchedVendor = budgetLines(i).VendorName
                result.BudgetLineRef = budgetLines(i).LineReference
                result.Confidence = MATCH_EXACT
                result.MatchMethod = "Exact"
                result.Notes = "Exact description match"
                CheckExactMatch = True
                Exit Function
            End If

            ' Description contains vendor name (or vice versa)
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
' CheckAliasMatch
'   Looks up known vendor aliases/alternate names from the Config sheet.
'   E.g., "MSFT" -> "Microsoft", "AWS" -> "Amazon Web Services"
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

    ' Check each alias to see if it appears in the description
    Dim key As Variant
    For Each key In aliases.Keys
        If InStr(1, desc, CStr(key), vbTextCompare) > 0 Then
            Dim canonicalName As String
            canonicalName = CStr(aliases(key))

            ' Now find the canonical name in budget lines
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

            ' Alias found but no budget line match - still useful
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
' CheckAccountCodeMatch
'   Matches by GL account code + cost center when description matching fails.
'   Useful for adjustment entries where vendor name is stripped.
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
        ' Match on account code
        If StrComp(Trim(actualsLine.AccountCode), Trim(budgetLines(i).AccountCode), vbTextCompare) = 0 Then
            ' Bonus: also match cost center if available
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

    ' Single candidate = higher confidence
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
        ' Multiple candidates - pick best by amount proximity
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
' CheckFuzzyMatch
'   Token-based similarity scoring. Splits description into tokens and
'   compares against budget vendor names using Jaccard-like similarity.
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

            ' Boost score if account codes also match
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

    ' Apply threshold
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
' Fuzzy Matching Helpers
'===============================================================================
Private Function CleanDescription(raw As String) As String
    Dim s As String
    s = UCase(Trim(raw))

    ' Remove common noise words / prefixes
    Dim noise As Variant
    noise = Array("INV ", "INV#", "INVOICE ", "PO ", "PO#", "PAYMENT ", "PMT ", _
                  "CHECK ", "CHK ", "ACH ", "WIRE ", "EFT ", "CREDIT ", "DEBIT ", _
                  "REF ", "REF#", "TRANS ", "XFER ")

    Dim n As Variant
    For Each n In noise
        s = Replace(s, CStr(n), " ")
    Next n

    ' Remove numbers that look like reference IDs (5+ digits)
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
                ' Keep short numbers (might be meaningful like "365" in "Office 365")
                If digitRun > 0 Then result = result & Mid(s, j - digitRun, digitRun)
            End If
            digitRun = 0
            result = result & ch
        End If
    Next j

    ' Collapse spaces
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

    ' Remove very short tokens (1-2 chars) that add noise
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
                ' Partial match: one token starts with the other
                If Left(tokens1(i), 4) = Left(tokens2(j), 4) Then
                    matchCount = matchCount + 0.6
                    Exit For
                End If
            End If
        Next j
    Next i

    ' Jaccard-style: intersection / union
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
' Sheet Helpers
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
