VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
'===============================================================================
' ThisWorkbook - Workbook Event Handlers
'===============================================================================
' Auto-initializes the toolbar and keyboard shortcuts when the workbook opens.
'===============================================================================
Option Explicit

Private Sub Workbook_Open()
    ' Initialize the custom toolbar
    SetupToolbar

    ' Register keyboard shortcuts
    SetupShortcuts

    ' Prompt first-time users
    If Not SheetExists("Actuals") And Not SheetExists("Budget") Then
        Dim resp As VbMsgBoxResult
        resp = MsgBox( _
            "Welcome to the Vendor Cleaning Tool!" & vbCrLf & vbCrLf & _
            "It looks like this is your first time. Would you like to set up " & _
            "the template sheets (Actuals, Budget, Config)?" & vbCrLf & vbCrLf & _
            "You can also do this later via the toolbar button.", _
            vbYesNo + vbInformation, "Vendor Cleaner Setup" _
        )
        If resp = vbYes Then
            SetupTemplateSheets
        End If
    End If
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    ' Clean up toolbar and shortcuts
    On Error Resume Next
    Application.CommandBars("VendorCleaner").Delete
    ClearShortcuts
    On Error GoTo 0
End Sub

Private Function SheetExists(sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(sheetName)
    SheetExists = (Not ws Is Nothing)
    On Error GoTo 0
End Function
