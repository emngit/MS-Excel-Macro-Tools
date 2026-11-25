Attribute VB_Name = "ThisWorkbook"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Option Explicit

'=========================================================
' WORKSHEET NAMES
'=========================================================
Private Const SOURCE_SHEET As String = "Invoice Report"
Private Const LOOKUP_SHEET As String = "Dispute Summary Report"
Private Const DBW_SHEET As String = "DBW"
Private Const PPG_SHEET As String = "PPG"

Private Const SAVED_SHEET As String = "DBW Saved Data"
Private Const READY_TO_CLEAR_SHEET As String = "Ready to Clear"
Private Const INVALID_SHEET As String = "Invalid Line Items"
Private Const HISTORY_SHEET As String = "DBW History"

'=========================================================
' DBW SETTINGS
'=========================================================
Private Const FIRST_DATA_ROW As Long = 8
Private Const LAST_DATA_ROW As Long = 1000

Private Const TABLE_HEADER_ROW As Long = 7
Private Const FIRST_DATA_COLUMN As Long = 1         'A
Private Const LAST_SAVED_COLUMN As Long = 39        'AM

Private Const CLEAR_COLUMN As Long = 40             'AN
Private Const INVALID_COLUMN As Long = 41           'AO
Private Const KEY_COLUMN As Long = 42               'AP
Private Const SOURCE_ROW_COLUMN As Long = 43        'AQ

'=========================================================
' DBW FIELD COLUMNS
'=========================================================
Private Const COL_LINE_NUMBER As Long = 1           'A  (new)
Private Const COL_CLIENT As Long = 2                'B
Private Const COL_CUSTOMER As Long = 3              'C
Private Const COL_INVOICE As Long = 4               'D

Private Const COL_ITEM_CODE As Long = 5             'E
Private Const COL_CASE_UPC_10 As Long = 6           'F
Private Const COL_CASE_UPC_5 As Long = 7            'G
Private Const COL_ITEM_UPC_10 As Long = 8           'H
Private Const COL_ITEM_UPC_5 As Long = 9            'I

Private Const COL_DESCRIPTION As Long = 10          'J
Private Const COL_PPG_PROMO_FAMILY As Long = 15     'O
Private Const COL_DBW_GROUP As Long = 17            'Q
Private Const COL_PACK As Long = 11                 'K
Private Const COL_SIZE As Long = 12                 'L

Private Const COL_RATE As Long = 19                 'S
Private Const COL_QUANTITY As Long = 20             'T
Private Const COL_TOTAL As Long = 22                'V

Private Const COL_ALLOWANCE As Long = 24            'X
Private Const COL_START_DATE As Long = 25           'Y
Private Const COL_END_DATE As Long = 26             'Z
Private Const COL_CONTRACT As Long = 28             'AB
Private Const COL_CONTRACT_START_DATE As Long = 29   'AC
Private Const COL_CONTRACT_END_DATE As Long = 30     'AD

Private Const COL_ACOSTA_EVENT As Long = 34         'AH
Private Const COL_PROMO_ID As Long = 35             'AI
Private Const COL_CHECK_REMIT As Long = 38          'AL
Private Const SOURCE_COL_QUANTITY As Long = 28        'AB
Private Const SOURCE_COL_UNIT_RATE As Long = 29       'AC
Private Const SOURCE_COL_TOTAL As Long = 30           'AD
Private Const SOURCE_COL_PACK As Long = 33            'AG
Private Const SOURCE_COL_SIZE As Long = 34            'AH
Private Const SOURCE_COL_ALLOWANCE_TYPE As Long = 38  'AL
Private Const SOURCE_COL_START_DATE As Long = 39      'AM
Private Const SOURCE_COL_END_DATE As Long = 40        'AN

'=========================================================
' PPG LOOKUP COLUMNS
'=========================================================
Private Const PPG_COL_ITEM_CODE As Long = 7          'G
Private Const PPG_COL_PROMO_FAMILY As Long = 18      'R
Private Const PPG_COL_ITEM_UPC As Long = 24          'X
Private Const PPG_COL_CASE_UPC As Long = 27          'AA
Private Const PPG_COL_DBW_GROUP As Long = 29          'AC
Private Const PPG_FIRST_DATA_ROW As Long = 2
Private Const PPG_NO_MATCH_VALUE As String = "Not Found"

'=========================================================
' SAVED DATA COLUMNS
'=========================================================
Private Const SAVE_KEY As Long = 1
Private Const SAVE_STATUS As Long = 2
Private Const SAVE_UPDATED_AT As Long = 3
Private Const SAVE_UPDATED_BY As Long = 4
Private Const SAVE_DATA_START As Long = 5

Private Const MAX_HEADER_ROW As Long = 100


'=========================================================
' SET UP ACOSTA DBW TOOL DASHBOARD
'=========================================================
Public Sub SetupDBWToolDashboard( _
    Optional ByVal ShowCompletionMessage As Boolean = True)

    Const TITLE_RANGE As String = "A1:E1"
    Const SEARCH_CELL As String = "B3"

    Dim DashboardSheet As Worksheet
    Dim OriginalEvents As Boolean
    Dim OriginalScreenUpdating As Boolean
    Dim OriginalAlerts As Boolean
    Dim SettingsCaptured As Boolean
    Dim ErrorNumber As Long
    Dim ErrorDescription As String

    On Error GoTo ErrorHandler

    Set DashboardSheet = RequiredWorksheet( _
        ThisWorkbook, _
        DBW_SHEET)

    OriginalEvents = Application.EnableEvents
    OriginalScreenUpdating = Application.ScreenUpdating
    OriginalAlerts = Application.DisplayAlerts
    SettingsCaptured = True

    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    With DashboardSheet

        '--- Insert Line Number column A if not already present ---
        If Trim$(CStr(.Cells(TABLE_HEADER_ROW, 1).Value2)) <> "Line #" Then
            .Columns(1).Insert Shift:=xlToRight
        End If

        '--- Clear saved data so old column layout does not corrupt new layout ---
        Dim SavedDataSheet As Worksheet
        Set SavedDataSheet = FindWorksheet(ThisWorkbook, SAVED_SHEET)
        If Not SavedDataSheet Is Nothing Then
            SavedDataSheet.Cells.ClearContents
        End If

        '--- Clear and unmerge the full dashboard area ---
        On Error Resume Next
        .Range("A1:AO6").UnMerge
        On Error GoTo 0
        .Range("A1:AO6").ClearContents
        .Range("A1:AO6").ClearFormats

        '--- Row heights ---
        .Rows(1).RowHeight = 30
        .Rows("2:4").RowHeight = 22
        .Rows(5).RowHeight = 6
        .Rows(6).RowHeight = 6
        .Rows(TABLE_HEADER_ROW).RowHeight = 48

        '--- Column widths ---
        .Columns("A").ColumnWidth = 22
        .Columns("B").ColumnWidth = 22
        .Columns("C").ColumnWidth = 20
        .Columns("D").ColumnWidth = 20
        .Columns("E").ColumnWidth = 18
        .Columns("F").ColumnWidth = 10
        .Columns("G").ColumnWidth = 10
        .Columns("H").ColumnWidth = 10
        .Columns("I").ColumnWidth = 24
        .Columns("J").ColumnWidth = 8
        .Columns("K").ColumnWidth = 8
        .Columns("L").ColumnWidth = 10
        .Columns("M").ColumnWidth = 10
        .Columns("N").ColumnWidth = 14
        .Columns("O").ColumnWidth = 10
        .Columns("P").ColumnWidth = 14
        .Columns("Q").ColumnWidth = 10
        .Columns("R").ColumnWidth = 12
        .Columns("S").ColumnWidth = 10
        .Columns("T").ColumnWidth = 10
        .Columns("U").ColumnWidth = 12
        .Columns("V").ColumnWidth = 10
        .Columns("W").ColumnWidth = 14
        .Columns("X").ColumnWidth = 12
        .Columns("Y").ColumnWidth = 12
        .Columns("Z").ColumnWidth = 10
        .Columns("AA").ColumnWidth = 14
        .Columns("AB").ColumnWidth = 10
        .Columns("AC").ColumnWidth = 10
        .Columns("AD").ColumnWidth = 10
        .Columns("AE").ColumnWidth = 10
        .Columns("AF").ColumnWidth = 10
        .Columns("AG").ColumnWidth = 14
        .Columns("AH").ColumnWidth = 14
        .Columns("AI").ColumnWidth = 10
        .Columns("AJ").ColumnWidth = 10
        .Columns("AK").ColumnWidth = 10
        .Columns("AL").ColumnWidth = 14
        .Columns("AM").ColumnWidth = 0.5
        .Columns("AN").ColumnWidth = 14
        .Columns("AO").ColumnWidth = 10

        '--- Title bar: dark navy A1:E1 ---
        .Range(TITLE_RANGE).Merge
        With .Range(TITLE_RANGE)
            .Value = "ACOSTA DBW TOOL"
            .Interior.Pattern = xlSolid
            .Interior.Color = RGB(13, 31, 61)
            .Font.Name = "Calibri"
            .Font.Size = 16
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Borders.LineStyle = xlNone
        End With

        'Extend dark title bar across F1:AN1
        With .Range("F1:AN1")
            .Interior.Pattern = xlSolid
            .Interior.Color = RGB(13, 31, 61)
            .Borders.LineStyle = xlNone
        End With

        '--- Dashboard input area rows 2-4 ---
        'Left panel A2:C4 light background
        With .Range("A2:C4")
            .Interior.Pattern = xlSolid
            .Interior.Color = RGB(235, 241, 250)
            .Borders.LineStyle = xlNone
        End With

        'Right panel D2:E4 light background
        With .Range("D2:E4")
            .Interior.Pattern = xlSolid
            .Interior.Color = RGB(235, 241, 250)
            .Borders.LineStyle = xlNone
        End With

        'Rest of rows 2-4 dark navy
        With .Range("F2:AN4")
            .Interior.Pattern = xlSolid
            .Interior.Color = RGB(13, 31, 61)
            .Borders.LineStyle = xlNone
        End With

        'Left-side labels and inputs
        FormatDashboardLabel .Range("A2"), "ACTIVITY SEQ#"
        FormatDashboardInput .Range("B2"), "@"

        FormatDashboardLabel .Range("A3"), "INVOICE REFERENCE"
        FormatDashboardInput .Range(SEARCH_CELL), "@"
        .Range(SEARCH_CELL).Font.Bold = True

        FormatDashboardLabel .Range("A4"), "CLIENT REFERENCE"
        FormatDashboardInput .Range("B4"), "@"

        'Right-side labels and inputs
        FormatDashboardLabel .Range("D2"), "DEDUCTION AMOUNT"
        FormatDashboardInput .Range("E2"), "#,##0.00"

        FormatDashboardLabel .Range("D3"), "PROMOTION TYPE"
        FormatDashboardInput .Range("E3"), "@"

        FormatDashboardLabel .Range("D4"), "CLIENT REFERENCE"
        FormatDashboardInput .Range("E4"), "@"

        '--- Thin separator rows 5-6 dark navy ---
        With .Range("A5:AN6")
            .Interior.Pattern = xlSolid
            .Interior.Color = RGB(13, 31, 61)
            .Borders.LineStyle = xlNone
        End With

        'Wire SAVE, READY TO CLEAR, and INVALID buttons
        ConfigureDBWActionButtons DashboardSheet

        '--- Table header row 7: dark navy ---
        With .Range( _
                .Cells(TABLE_HEADER_ROW, FIRST_DATA_COLUMN), _
                .Cells(TABLE_HEADER_ROW, INVALID_COLUMN))
            .Interior.Pattern = xlSolid
            .Interior.Color = RGB(13, 31, 61)
            .Font.Name = "Calibri"
            .Font.Size = 9
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .WrapText = True
            .Borders.LineStyle = xlNone
        End With

        .Cells(TABLE_HEADER_ROW, COL_LINE_NUMBER).Value = "Line #"
        .Cells(TABLE_HEADER_ROW, COL_CLIENT).Value = "Client Sign On"
        .Cells(TABLE_HEADER_ROW, COL_CUSTOMER).Value = "Customer Sign On"
        .Cells(TABLE_HEADER_ROW, COL_INVOICE).Value = "Invoice Number"
        .Cells(TABLE_HEADER_ROW, COL_ITEM_CODE).Value = "Item Code"
        .Cells(TABLE_HEADER_ROW, COL_CASE_UPC_10).Value = "10-Digit Case UPC"
        .Cells(TABLE_HEADER_ROW, COL_CASE_UPC_5).Value = "5-Digit Case UPC"
        .Cells(TABLE_HEADER_ROW, COL_ITEM_UPC_10).Value = "10-Digit Item UPC"
        .Cells(TABLE_HEADER_ROW, COL_ITEM_UPC_5).Value = "5-Digit Item UPC"
        .Cells(TABLE_HEADER_ROW, COL_DESCRIPTION).Value = "Product Description"
        .Cells(TABLE_HEADER_ROW, COL_PACK).Value = "Pack"
        .Cells(TABLE_HEADER_ROW, COL_SIZE).Value = "Size"
        .Cells(TABLE_HEADER_ROW, 13).Value = "Case Cost"
        .Cells(TABLE_HEADER_ROW, 14).Value = "Unit Cost"
        .Cells(TABLE_HEADER_ROW, COL_PPG_PROMO_FAMILY).Value = "PPG/Promo Family"
        .Cells(TABLE_HEADER_ROW, 16).Value = "Category"
        .Cells(TABLE_HEADER_ROW, COL_DBW_GROUP).Value = "DBW Group"
        .Cells(TABLE_HEADER_ROW, 18).Value = "Per Case Allowance Rate"
        .Cells(TABLE_HEADER_ROW, COL_RATE).Value = "Per Unit Allowance Rate"
        .Cells(TABLE_HEADER_ROW, COL_QUANTITY).Value = "Qty"
        .Cells(TABLE_HEADER_ROW, 21).Value = "Fee"
        .Cells(TABLE_HEADER_ROW, COL_TOTAL).Value = "*Total"
        .Cells(TABLE_HEADER_ROW, 23).Value = "Reason or Deduction Type"
        .Cells(TABLE_HEADER_ROW, COL_ALLOWANCE).Value = "Allowance Type"
        .Cells(TABLE_HEADER_ROW, COL_START_DATE).Value = "Invoice Performance Start Date"
        .Cells(TABLE_HEADER_ROW, COL_END_DATE).Value = "Invoice Performance End Date"
        .Cells(TABLE_HEADER_ROW, 27).Value = "Division"
        .Cells(TABLE_HEADER_ROW, COL_CONTRACT).Value = "Contract #"
        .Cells(TABLE_HEADER_ROW, COL_CONTRACT_START_DATE).Value = "Contract Performance Start Date"
        .Cells(TABLE_HEADER_ROW, COL_CONTRACT_END_DATE).Value = "Contract Performance End Date"
        .Cells(TABLE_HEADER_ROW, 31).Value = "Contract Validation"
        .Cells(TABLE_HEADER_ROW, 32).Value = "Shipped Cases"
        .Cells(TABLE_HEADER_ROW, 33).Value = "Shipment Report Validation"
        .Cells(TABLE_HEADER_ROW, COL_ACOSTA_EVENT).Value = "Acosta Event #"
        .Cells(TABLE_HEADER_ROW, COL_PROMO_ID).Value = "Promo ID"
        .Cells(TABLE_HEADER_ROW, 36).Value = "Remaining Fund"
        .Cells(TABLE_HEADER_ROW, 37).Value = "Promo Fund Status"
        .Cells(TABLE_HEADER_ROW, COL_CHECK_REMIT).Value = "Check Remit"
        With .Cells(TABLE_HEADER_ROW, CLEAR_COLUMN)
            .Value = Chr(9744) & " Ready to Clear"
            .HorizontalAlignment = xlCenter
        End With
        With .Cells(TABLE_HEADER_ROW, INVALID_COLUMN)
            .Value = Chr(9744) & " Invalid"
            .HorizontalAlignment = xlCenter
        End With

        '--- Data rows 8-1000: alternating white / light blue ---
        Dim DataRow As Long
        For DataRow = FIRST_DATA_ROW To LAST_DATA_ROW
            With .Range( _
                    .Cells(DataRow, FIRST_DATA_COLUMN), _
                    .Cells(DataRow, INVALID_COLUMN))
                .Interior.Pattern = xlSolid
                If DataRow Mod 2 = 0 Then
                    .Interior.Color = RGB(255, 255, 255)
                Else
                    .Interior.Color = RGB(221, 235, 247)
                End If
                .Font.Name = "Calibri"
                .Font.Size = 9
                .Font.Color = RGB(30, 30, 30)
                .Borders(xlInsideHorizontal).LineStyle = xlContinuous
                .Borders(xlInsideHorizontal).Color = RGB(189, 215, 238)
                .Borders(xlInsideHorizontal).Weight = xlHairline
                .Borders(xlInsideVertical).LineStyle = xlNone
                .Borders(xlEdgeBottom).LineStyle = xlNone
                .Borders(xlEdgeTop).LineStyle = xlNone
            End With
        Next DataRow

        'Keep internal tracking columns hidden.
        .Columns(KEY_COLUMN).Hidden = True
        .Columns(SOURCE_ROW_COLUMN).Hidden = True

    End With

SafeExit:

    On Error Resume Next

    If SettingsCaptured Then
        Application.EnableEvents = OriginalEvents
        Application.ScreenUpdating = OriginalScreenUpdating
        Application.DisplayAlerts = OriginalAlerts
    Else
        Application.EnableEvents = True
        Application.ScreenUpdating = True
        Application.DisplayAlerts = True
    End If

    On Error GoTo 0

    If ErrorNumber = 0 And ShowCompletionMessage Then
        DashboardSheet.Activate
        DashboardSheet.Range(SEARCH_CELL).Select

        MsgBox _
            "The ACOSTA DBW TOOL format was applied successfully." & _
            vbCrLf & vbCrLf & _
            "Enter the Invoice Reference in the green B3 field.", _
            vbInformation, _
            "DBW Tool Updated"
    End If

    Exit Sub

ErrorHandler:

    ErrorNumber = Err.Number
    ErrorDescription = Err.Description

    On Error Resume Next

    If SettingsCaptured Then
        Application.EnableEvents = OriginalEvents
        Application.ScreenUpdating = OriginalScreenUpdating
        Application.DisplayAlerts = OriginalAlerts
    Else
        Application.EnableEvents = True
        Application.ScreenUpdating = True
        Application.DisplayAlerts = True
    End If

    On Error GoTo 0

    If ShowCompletionMessage Then
        MsgBox _
            "The ACOSTA DBW TOOL format could not be applied." & _
            vbCrLf & vbCrLf & _
            "Error " & ErrorNumber & ": " & ErrorDescription, _
            vbCritical, _
            "Dashboard Setup Error"
    Else
        Err.Raise ErrorNumber, _
            "SetupDBWToolDashboard", _
            ErrorDescription
    End If

End Sub

Private Sub FormatDashboardLabel( _
    ByVal TargetCell As Range, _
    ByVal LabelText As String)

    If TargetCell Is Nothing Then Exit Sub

    With TargetCell
        .Value = LabelText
        .Interior.Pattern = xlSolid
        .Interior.Color = RGB(31, 78, 121)
        .Font.Name = "Calibri"
        .Font.Size = 10
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(255, 255, 255)
        .Borders.Weight = xlThin
    End With

End Sub

Private Sub FormatDashboardInput( _
    ByVal TargetCell As Range, _
    ByVal RequiredNumberFormat As String)

    If TargetCell Is Nothing Then Exit Sub

    With TargetCell
        .Interior.Pattern = xlSolid
        .Interior.Color = RGB(146, 230, 164)
        .Font.Name = "Calibri"
        .Font.Size = 10
        .Font.Bold = False
        .Font.Color = RGB(0, 0, 0)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(255, 255, 255)
        .Borders.Weight = xlThin
        .NumberFormat = RequiredNumberFormat
    End With

End Sub

Private Sub ClearDashboardArea( _
    ByVal TargetRange As Range)

    If TargetRange Is Nothing Then Exit Sub

    If TargetRange.MergeCells Then
        TargetRange.UnMerge
    End If

    With TargetRange
        .ClearContents
        .ClearFormats
        .Interior.Pattern = xlNone
        .Borders.LineStyle = xlNone
    End With

End Sub



'=========================================================
' ACTIVITY SEQUENCE LOOKUP FROM DISPUTE SUMMARY REPORT
'=========================================================
Public Function PopulateDBWHeaderFromActivity( _
    ByVal DBWSheet As Worksheet, _
    ByVal ActivitySequence As String) As String

    Dim LookupSheet As Worksheet
    Dim HeaderRow As Long
    Dim LastLookupRow As Long
    Dim ActivityColumn As Long
    Dim InvoiceReferenceColumn As Long
    Dim ClientReferenceColumn As Long
    Dim DeductionAmountColumn As Long
    Dim PromotionTypeColumn As Long
    Dim CurrentRow As Long
    Dim RequestedActivity As String
    Dim CurrentActivity As String
    Dim InvoiceReference As String

    If DBWSheet Is Nothing Then
        Err.Raise _
            vbObjectError + 1400, _
            "PopulateDBWHeaderFromActivity", _
            "The DBW worksheet was not supplied."
    End If

    RequestedActivity = NormalizeKeyPart(ActivitySequence)
    If Len(RequestedActivity) = 0 Then Exit Function

    Set LookupSheet = RequiredWorksheet( _
        DBWSheet.Parent, _
        LOOKUP_SHEET)

    HeaderRow = 1

    ActivityColumn = FindColumn( _
        LookupSheet, _
        HeaderRow, _
        Array("Activityseq", "Activity Seq", "Activity Sequence"))

    InvoiceReferenceColumn = FindColumn( _
        LookupSheet, _
        HeaderRow, _
        Array( _
            "ClientCustDeductionRef", _
            "Client Customer Deduction Ref", _
            "Invoice Reference"))

    ClientReferenceColumn = FindColumn( _
        LookupSheet, _
        HeaderRow, _
        Array( _
            "ClientDeductionRef", _
            "Client Deduction Ref", _
            "Client Reference"))

    DeductionAmountColumn = FindColumn( _
        LookupSheet, _
        HeaderRow, _
        Array( _
            "DisputeAmount", _
            "DeductionAmtOutstanding", _
            "Deduction Amount"))

    PromotionTypeColumn = FindColumn( _
        LookupSheet, _
        HeaderRow, _
        Array("PromotionType", "Promotion Type"))

    RequireColumn ActivityColumn, "Activityseq"
    RequireColumn InvoiceReferenceColumn, "ClientCustDeductionRef"
    RequireColumn ClientReferenceColumn, "ClientDeductionRef"
    RequireColumn DeductionAmountColumn, "DisputeAmount"
    RequireColumn PromotionTypeColumn, "PromotionType"

    LastLookupRow = LookupSheet.Cells( _
        LookupSheet.Rows.Count, _
        ActivityColumn).End(xlUp).Row

    For CurrentRow = HeaderRow + 1 To LastLookupRow

        CurrentActivity = NormalizeKeyPart( _
            ReadCellText(LookupSheet.Cells( _
                CurrentRow, _
                ActivityColumn)))

        If StrComp( _
                CurrentActivity, _
                RequestedActivity, _
                vbTextCompare) = 0 Then

            InvoiceReference = ReadCellText( _
                LookupSheet.Cells( _
                    CurrentRow, _
                    InvoiceReferenceColumn))

            WriteText DBWSheet.Range("B3"), InvoiceReference

            WriteText _
                DBWSheet.Range("B4"), _
                ReadCellText(LookupSheet.Cells( _
                    CurrentRow, _
                    ClientReferenceColumn))

            CopyValue _
                LookupSheet.Cells( _
                    CurrentRow, _
                    DeductionAmountColumn), _
                DBWSheet.Range("E2")

            DBWSheet.Range("E2").NumberFormat = "#,##0.00"

            WriteText _
                DBWSheet.Range("E3"), _
                ReadCellText(LookupSheet.Cells( _
                    CurrentRow, _
                    PromotionTypeColumn))

            PopulateDBWHeaderFromActivity = InvoiceReference
            Exit Function

        End If

    Next CurrentRow

    DBWSheet.Range("B3,B4,E2,E3").ClearContents
    ClearInvoiceOutput DBWSheet

    Err.Raise _
        vbObjectError + 1401, _
        "PopulateDBWHeaderFromActivity", _
        "Activity Sequence '" & ActivitySequence & _
        "' was not found in Dispute Summary Report."

End Function

'=========================================================
' DBW HEADER AND LINE HISTORY
'=========================================================
Private Function EnsureDBWHistorySheet() As Worksheet

    Dim HistorySheet As Worksheet

    Set HistorySheet = FindWorksheet(ThisWorkbook, HISTORY_SHEET)

    If HistorySheet Is Nothing Then
        Set HistorySheet = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets( _
                ThisWorkbook.Worksheets.Count))
        HistorySheet.Name = HISTORY_SHEET
    End If

    With HistorySheet
        .Cells(1, 1).Value = "Invoice Reference"
        .Cells(1, 2).Value = "Activity Seq#"
        .Cells(1, 3).Value = "Client Reference"
        .Cells(1, 4).Value = "Deduction Amount"
        .Cells(1, 5).Value = "Promotion Type"
        .Cells(1, 6).Value = "Saved At"
        .Cells(1, 7).Value = "Saved By"
        .Rows(1).Font.Bold = True
        .Columns(1).NumberFormat = "@"
        .Columns(2).NumberFormat = "@"
        .Columns(3).NumberFormat = "@"
        .Columns(4).NumberFormat = "#,##0.00"
        .Columns(6).NumberFormat = "yyyy-mm-dd hh:mm:ss"
        .Visible = xlSheetVeryHidden
    End With

    Set EnsureDBWHistorySheet = HistorySheet

End Function

Public Sub SaveDBWHistory()

    Dim DBWSheet As Worksheet
    Dim HistorySheet As Worksheet
    Dim InvoiceReference As String
    Dim ActivitySequence As String
    Dim HistoryRow As Long
    Dim CurrentRow As Long
    Dim SavedLineCount As Long
    Dim OriginalEvents As Boolean
    Dim OriginalScreenUpdating As Boolean
    Dim SettingsCaptured As Boolean
    Dim ErrorNumber As Long
    Dim ErrorDescription As String

    On Error GoTo ErrorHandler

    Set DBWSheet = RequiredWorksheet(ThisWorkbook, DBW_SHEET)
    ActivitySequence = ReadCellText(DBWSheet.Range("B2"))
    InvoiceReference = ReadCellText(DBWSheet.Range("B3"))

    If Len(ActivitySequence) = 0 Then
        MsgBox _
            "Enter an Activity Sequence in B2 before saving.", _
            vbExclamation, _
            "Activity Sequence Required"
        Exit Sub
    End If

    If Len(InvoiceReference) = 0 Then
        MsgBox _
            "Enter an Invoice Reference in the green B3 field before saving.", _
            vbExclamation, _
            "Invoice Reference Required"
        Exit Sub
    End If

    OriginalEvents = Application.EnableEvents
    OriginalScreenUpdating = Application.ScreenUpdating
    SettingsCaptured = True

    Application.EnableEvents = False
    Application.ScreenUpdating = False

    Set HistorySheet = EnsureDBWHistorySheet()
    HistoryRow = FindDBWHistoryRow(HistorySheet, InvoiceReference)

    If HistoryRow = 0 Then
        HistoryRow = NextUsedRow(HistorySheet)
    End If

    With HistorySheet
        .Cells(HistoryRow, 1).NumberFormat = "@"
        .Cells(HistoryRow, 1).Value = InvoiceReference
        .Cells(HistoryRow, 2).NumberFormat = "@"
        .Cells(HistoryRow, 2).Value = DBWSheet.Range("B2").Value
        .Cells(HistoryRow, 3).NumberFormat = "@"
        .Cells(HistoryRow, 3).Value = DBWSheet.Range("B4").Value
        .Cells(HistoryRow, 4).Value = DBWSheet.Range("E2").Value
        .Cells(HistoryRow, 4).NumberFormat = "#,##0.00"
        .Cells(HistoryRow, 5).Value = DBWSheet.Range("E3").Value
        .Cells(HistoryRow, 6).Value = Now
        .Cells(HistoryRow, 6).NumberFormat = "yyyy-mm-dd hh:mm:ss"
        .Cells(HistoryRow, 7).Value = CurrentUserName()
    End With

    Dim LastPopulatedRow As Long

    LastPopulatedRow = DBWSheet.Cells( _
        DBWSheet.Rows.Count, _
        COL_INVOICE).End(xlUp).Row

    If LastPopulatedRow > LAST_DATA_ROW Then
        LastPopulatedRow = LAST_DATA_ROW
    End If

    If LastPopulatedRow >= FIRST_DATA_ROW Then
        For CurrentRow = FIRST_DATA_ROW To LastPopulatedRow
            If Len(ReadCellText(DBWSheet.Cells( _
                    CurrentRow, COL_INVOICE))) > 0 Then
                RefreshPPGPromoFamilyForRow DBWSheet, CurrentRow
                SaveDBWRow DBWSheet, CurrentRow
                SavedLineCount = SavedLineCount + 1
            End If
        Next CurrentRow
    End If

    'Physically save the history sheets and line data inside this file.
    ThisWorkbook.Save

SafeExit:

    On Error Resume Next

    If SettingsCaptured Then
        Application.EnableEvents = OriginalEvents
        Application.ScreenUpdating = OriginalScreenUpdating
    Else
        Application.EnableEvents = True
        Application.ScreenUpdating = True
    End If

    On Error GoTo 0

    If ErrorNumber = 0 Then
        MsgBox _
            "History was saved for Invoice Reference " & _
            InvoiceReference & "." & vbCrLf & vbCrLf & _
            CStr(SavedLineCount) & " line item(s) were saved for Activity Sequence " & _
            ActivitySequence & "." & vbCrLf & _
            "Loading the same Activity Sequence will restore these table values." & _
            vbCrLf & _
            "The information is stored inside this DBW file.", _
            vbInformation, _
            "DBW History Saved"
    End If

    Exit Sub

ErrorHandler:

    ErrorNumber = Err.Number
    ErrorDescription = Err.Description

    On Error Resume Next

    If SettingsCaptured Then
        Application.EnableEvents = OriginalEvents
        Application.ScreenUpdating = OriginalScreenUpdating
    Else
        Application.EnableEvents = True
        Application.ScreenUpdating = True
    End If

    On Error GoTo 0

    MsgBox _
        "The DBW history could not be saved." & _
        vbCrLf & vbCrLf & _
        "Error " & ErrorNumber & ": " & ErrorDescription, _
        vbCritical, _
        "DBW History Save Error"

End Sub

Public Sub RestoreDBWHeaderHistory( _
    ByVal DBWSheet As Worksheet, _
    ByVal InvoiceReference As String)

    Dim HistorySheet As Worksheet
    Dim HistoryRow As Long

    If DBWSheet Is Nothing Then Exit Sub

    InvoiceReference = Trim$(InvoiceReference)
    If Len(InvoiceReference) = 0 Then Exit Sub

    Set HistorySheet = EnsureDBWHistorySheet()
    HistoryRow = FindDBWHistoryRow(HistorySheet, InvoiceReference)

    If HistoryRow = 0 Then Exit Sub

    With DBWSheet
        .Range("B2").NumberFormat = "@"
        .Range("B2").Value = HistorySheet.Cells(HistoryRow, 2).Value
        .Range("B4").NumberFormat = "@"
        .Range("B4").Value = HistorySheet.Cells(HistoryRow, 3).Value
        .Range("E2").Value = HistorySheet.Cells(HistoryRow, 4).Value
        .Range("E2").NumberFormat = "#,##0.00"
        .Range("E3").Value = HistorySheet.Cells(HistoryRow, 5).Value
    End With

End Sub

Private Function FindDBWHistoryRow( _
    ByVal HistorySheet As Worksheet, _
    ByVal InvoiceReference As String) As Long

    Dim FoundCell As Range

    Set FoundCell = HistorySheet.Columns(1).Find( _
        What:=InvoiceReference, _
        After:=HistorySheet.Cells(1, 1), _
        LookIn:=xlValues, _
        LookAt:=xlWhole, _
        SearchOrder:=xlByRows, _
        SearchDirection:=xlNext, _
        MatchCase:=False)

    If Not FoundCell Is Nothing Then
        FindDBWHistoryRow = FoundCell.Row
    End If

End Function

Private Sub FormatActionButton( _
    ByVal TargetShape As Shape, _
    ByVal ButtonName As String, _
    ByVal ButtonText As String, _
    ByVal OnActionMacro As String, _
    ByVal FillColor As Long)

    If TargetShape Is Nothing Then Exit Sub

    TargetShape.Name = ButtonName
    TargetShape.OnAction = OnActionMacro

    'Fill color.
    With TargetShape.Fill
        .Visible = msoTrue
        .ForeColor.RGB = FillColor
        .Transparency = 0
    End With

    'No border.
    TargetShape.Line.Visible = msoFalse

    'Text via the reliable TextFrame/Characters API (avoids Error 5
    'from TextFrame2.Font.Fill.ForeColor on some configurations).
    With TargetShape.TextFrame
        .HorizontalAlignment = xlHAlignCenter
        .VerticalAlignment = xlVAlignCenter
    End With

    With TargetShape.TextFrame.Characters
        .Text = ButtonText
        With .Font
            .Name = "Calibri"
            .Size = 8
            .Bold = True
            .Color = RGB(255, 255, 255)
        End With
    End With

End Sub

Private Sub ConfigureDBWActionButtons( _
    ByVal DBWSheet As Worksheet)

    Const OLD_BUTTON_NAME As String = "btnSaveDBWHistory"
    Const BTN_RTC As String = "btnReadyToClear"
    Const BTN_INV As String = "btnInvalid"

    Dim CurrentShape As Shape
    Dim ShapeText As String
    Dim SaveButtonFound As Boolean
    Dim SaveShape As Shape
    Dim RtcShape As Shape
    Dim InvShape As Shape
    Dim SaveLeft As Double
    Dim SaveTop As Double
    Dim SaveHeight As Double

    If DBWSheet Is Nothing Then Exit Sub

    'Remove legacy generated button if present.
    On Error Resume Next
    DBWSheet.Shapes(OLD_BUTTON_NAME).Delete
    On Error GoTo 0

    'Wire the existing SAVE button and capture its position for placement.
    For Each CurrentShape In DBWSheet.Shapes
        ShapeText = ShapeDisplayedText(CurrentShape)
        If StrComp(Trim$(ShapeText), "SAVE", vbTextCompare) = 0 Then
            CurrentShape.OnAction = "'" & ThisWorkbook.Name & "'!SaveDBWHistory"
            Set SaveShape = CurrentShape
            SaveButtonFound = True
            Exit For
        End If
    Next CurrentShape

    If Not SaveButtonFound Then
        Err.Raise _
            vbObjectError + 1500, _
            "ConfigureDBWActionButtons", _
            "The existing SAVE button was not found on the DBW worksheet."
    End If

    'Remove existing generated action buttons so setup is idempotent.
    On Error Resume Next
    DBWSheet.Shapes(BTN_RTC).Delete
    DBWSheet.Shapes(BTN_INV).Delete
    On Error GoTo 0

    'Place new buttons to the right of the SAVE button.
    SaveLeft = SaveShape.Left
    SaveTop = SaveShape.Top
    SaveHeight = SaveShape.Height

    Dim BtnWidth As Double
    BtnWidth = 90

    'READY TO CLEAR button (green, matching save button style).
    Set RtcShape = DBWSheet.Shapes.AddShape( _
        msoShapeRoundedRectangle, _
        SaveLeft + SaveShape.Width + 6, _
        SaveTop, _
        BtnWidth, _
        SaveHeight)

    FormatActionButton RtcShape, BTN_RTC, _
        "READY TO CLEAR", _
        "'" & ThisWorkbook.Name & "'!ProcessSelectedReadyToClear", _
        RGB(0, 112, 0)

    'INVALID button (red).
    Set InvShape = DBWSheet.Shapes.AddShape( _
        msoShapeRoundedRectangle, _
        RtcShape.Left + BtnWidth + 6, _
        SaveTop, _
        BtnWidth, _
        SaveHeight)

    FormatActionButton InvShape, BTN_INV, _
        "INVALID", _
        "'" & ThisWorkbook.Name & "'!ProcessSelectedInvalid", _
        RGB(192, 0, 0)

End Sub

'=========================================================
' PROCESS ALL CHECKED READY-TO-CLEAR ROWS
'=========================================================
Public Sub ProcessSelectedReadyToClear()

    Dim DBWSheet As Worksheet
    Dim CurrentRow As Long
    Dim LastRow As Long
    Dim CellValue As String
    Dim ProcessedCount As Long

    Dim OriginalEvents As Boolean
    Dim OriginalScreenUpdating As Boolean
    Dim ErrorNumber As Long
    Dim ErrorDescription As String

    On Error GoTo ErrorHandler

    Set DBWSheet = RequiredWorksheet(ThisWorkbook, DBW_SHEET)

    LastRow = DBWSheet.Cells( _
        DBWSheet.Rows.Count, COL_INVOICE).End(xlUp).Row

    If LastRow < FIRST_DATA_ROW Then
        MsgBox "No data rows are present.", vbInformation, "Ready to Clear"
        Exit Sub
    End If

    If LastRow > LAST_DATA_ROW Then LastRow = LAST_DATA_ROW

    'Collect checked rows (checked = Chr(9745)).
    Dim CheckedRows() As Long
    Dim CheckedCount As Long
    ReDim CheckedRows(FIRST_DATA_ROW To LastRow)

    For CurrentRow = FIRST_DATA_ROW To LastRow
        CellValue = Trim$(CStr( _
            DBWSheet.Cells(CurrentRow, CLEAR_COLUMN).Value2))
        If CellValue = Chr(9745) Then
            CheckedCount = CheckedCount + 1
            CheckedRows(CheckedCount) = CurrentRow
        End If
    Next CurrentRow

    If CheckedCount = 0 Then
        MsgBox _
            "No rows are checked for Ready to Clear." & vbCrLf & _
            "Click the " & Chr(9744) & " checkbox in the Ready to Clear column to select rows.", _
            vbInformation, "Ready to Clear"
        Exit Sub
    End If

    If MsgBox( _
            "Move " & CheckedCount & " checked row(s) to Ready to Clear?" & _
            vbCrLf & vbCrLf & "Invoice Report will not be changed.", _
            vbQuestion + vbYesNo + vbDefaultButton2, _
            "Confirm Ready to Clear") <> vbYes Then
        Exit Sub
    End If

    OriginalEvents = Application.EnableEvents
    OriginalScreenUpdating = Application.ScreenUpdating
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    'Process in reverse order so row deletions don't shift indices.
    Dim i As Long
    For i = CheckedCount To 1 Step -1
        CurrentRow = CheckedRows(i)

        Dim PromoID As String
        PromoID = ReadCellText(DBWSheet.Cells(CurrentRow, COL_PROMO_ID))

        If Len(PromoID) = 0 Then
            MsgBox _
                "Row " & CurrentRow & " has no Promo ID and was skipped.", _
                vbExclamation, "Promo ID Required"
        Else
            SaveDBWRow DBWSheet, CurrentRow
            ArchiveDBWRow DBWSheet, CurrentRow, READY_TO_CLEAR_SHEET, "READY TO CLEAR", ""
            UpdateSavedStatus _
                ReadCellText(DBWSheet.Cells(CurrentRow, KEY_COLUMN)), _
                "READY TO CLEAR"
            DBWSheet.Range( _
                DBWSheet.Cells(CurrentRow, FIRST_DATA_COLUMN), _
                DBWSheet.Cells(CurrentRow, SOURCE_ROW_COLUMN)).Delete Shift:=xlUp
            ProcessedCount = ProcessedCount + 1
        End If
    Next i

SafeExit:

    On Error Resume Next
    Application.EnableEvents = OriginalEvents
    Application.ScreenUpdating = OriginalScreenUpdating
    On Error GoTo 0

    RefreshAllDBWLineActions DBWSheet

    If ErrorNumber = 0 And ProcessedCount > 0 Then
        MsgBox _
            ProcessedCount & " row(s) moved to Ready to Clear.", _
            vbInformation, "Ready to Clear"
    End If

    Exit Sub

ErrorHandler:

    ErrorNumber = Err.Number
    ErrorDescription = Err.Description

    On Error Resume Next
    Application.EnableEvents = OriginalEvents
    Application.ScreenUpdating = OriginalScreenUpdating
    On Error GoTo 0

    MsgBox _
        "Ready to Clear could not be completed." & _
        vbCrLf & vbCrLf & "Error " & ErrorNumber & ": " & ErrorDescription, _
        vbCritical, "Ready to Clear Error"

End Sub

'=========================================================
' PROCESS ALL CHECKED INVALID ROWS
'=========================================================
Public Sub ProcessSelectedInvalid()

    Dim DBWSheet As Worksheet
    Dim CurrentRow As Long
    Dim LastRow As Long
    Dim CellValue As String
    Dim ProcessedCount As Long
    Dim Reason As String
    Dim ReasonResponse As Variant

    Dim OriginalEvents As Boolean
    Dim OriginalScreenUpdating As Boolean
    Dim ErrorNumber As Long
    Dim ErrorDescription As String

    On Error GoTo ErrorHandler

    Set DBWSheet = RequiredWorksheet(ThisWorkbook, DBW_SHEET)

    LastRow = DBWSheet.Cells( _
        DBWSheet.Rows.Count, COL_INVOICE).End(xlUp).Row

    If LastRow < FIRST_DATA_ROW Then
        MsgBox "No data rows are present.", vbInformation, "Invalid"
        Exit Sub
    End If

    If LastRow > LAST_DATA_ROW Then LastRow = LAST_DATA_ROW

    'Collect checked rows.
    Dim CheckedRows() As Long
    Dim CheckedCount As Long
    ReDim CheckedRows(FIRST_DATA_ROW To LastRow)

    For CurrentRow = FIRST_DATA_ROW To LastRow
        CellValue = Trim$(CStr( _
            DBWSheet.Cells(CurrentRow, INVALID_COLUMN).Value2))
        If CellValue = Chr(9745) Then
            CheckedCount = CheckedCount + 1
            CheckedRows(CheckedCount) = CurrentRow
        End If
    Next CurrentRow

    If CheckedCount = 0 Then
        MsgBox _
            "No rows are checked for Invalid." & vbCrLf & _
            "Click the " & Chr(9744) & " checkbox in the Invalid column to select rows.", _
            vbInformation, "Invalid"
        Exit Sub
    End If

    'Ask for a single reason that applies to all checked rows.
    ReasonResponse = Application.InputBox( _
        Prompt:= _
            "Enter the reason these " & CheckedCount & " row(s) are invalid.", _
        Title:="Invalid Line Item Reason", _
        Type:=2)

    If VarType(ReasonResponse) = vbBoolean Then
        If ReasonResponse = False Then Exit Sub
    End If

    Reason = Trim$(CStr(ReasonResponse))

    If Len(Reason) = 0 Then
        MsgBox "An invalid reason is required.", vbExclamation, "Reason Required"
        Exit Sub
    End If

    If MsgBox( _
            "Mark " & CheckedCount & " checked row(s) as Invalid?" & _
            vbCrLf & vbCrLf & "Invoice Report will not be changed.", _
            vbQuestion + vbYesNo + vbDefaultButton2, _
            "Confirm Invalid") <> vbYes Then
        Exit Sub
    End If

    OriginalEvents = Application.EnableEvents
    OriginalScreenUpdating = Application.ScreenUpdating
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    'Process in reverse order so row deletions don't shift indices.
    Dim i As Long
    For i = CheckedCount To 1 Step -1
        CurrentRow = CheckedRows(i)
        SaveDBWRow DBWSheet, CurrentRow
        ArchiveDBWRow DBWSheet, CurrentRow, INVALID_SHEET, "INVALID", Reason
        UpdateSavedStatus _
            ReadCellText(DBWSheet.Cells(CurrentRow, KEY_COLUMN)), _
            "INVALID"
        DBWSheet.Range( _
            DBWSheet.Cells(CurrentRow, FIRST_DATA_COLUMN), _
            DBWSheet.Cells(CurrentRow, SOURCE_ROW_COLUMN)).Delete Shift:=xlUp
        ProcessedCount = ProcessedCount + 1
    Next i

SafeExit:

    On Error Resume Next
    Application.EnableEvents = OriginalEvents
    Application.ScreenUpdating = OriginalScreenUpdating
    On Error GoTo 0

    RefreshAllDBWLineActions DBWSheet

    If ErrorNumber = 0 And ProcessedCount > 0 Then
        MsgBox _
            ProcessedCount & " row(s) marked as Invalid.", _
            vbInformation, "Invalid"
    End If

    Exit Sub

ErrorHandler:

    ErrorNumber = Err.Number
    ErrorDescription = Err.Description

    On Error Resume Next
    Application.EnableEvents = OriginalEvents
    Application.ScreenUpdating = OriginalScreenUpdating
    On Error GoTo 0

    MsgBox _
        "Invalid could not be completed." & _
        vbCrLf & vbCrLf & "Error " & ErrorNumber & ": " & ErrorDescription, _
        vbCritical, "Invalid Error"

End Sub

Private Function ShapeDisplayedText( _
    ByVal TargetShape As Shape) As String

    If TargetShape Is Nothing Then Exit Function

    On Error Resume Next

    ShapeDisplayedText = Trim$( _
        TargetShape.TextFrame2.TextRange.Text)

    If Len(ShapeDisplayedText) = 0 Then
        ShapeDisplayedText = Trim$( _
            TargetShape.TextFrame.Characters.Text)
    End If

    On Error GoTo 0

End Function

'=========================================================
' CREATE STORAGE SHEETS
'=========================================================
Public Sub EnsureDBWStorageSheets()

    EnsureSavedDataSheet
    EnsureArchiveSheet READY_TO_CLEAR_SHEET
    EnsureArchiveSheet INVALID_SHEET
    EnsureDBWHistorySheet

End Sub

Private Function EnsureSavedDataSheet() As Worksheet

    Dim TargetSheet As Worksheet
    Dim ColumnNumber As Long

    Set TargetSheet = FindWorksheet(ThisWorkbook, SAVED_SHEET)

    If TargetSheet Is Nothing Then

        Set TargetSheet = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets( _
                ThisWorkbook.Worksheets.Count))

        TargetSheet.Name = SAVED_SHEET

    End If

    TargetSheet.Cells(1, SAVE_KEY).Value = "Record Key"
    TargetSheet.Cells(1, SAVE_STATUS).Value = "Status"
    TargetSheet.Cells(1, SAVE_UPDATED_AT).Value = "Updated At"
    TargetSheet.Cells(1, SAVE_UPDATED_BY).Value = "Updated By"

    For ColumnNumber = FIRST_DATA_COLUMN To LAST_SAVED_COLUMN

        TargetSheet.Cells( _
            1, _
            SAVE_DATA_START + ColumnNumber - 1).Value = _
            "DBW " & ColumnLetter(ColumnNumber)

    Next ColumnNumber

    TargetSheet.Rows(1).Font.Bold = True
    TargetSheet.Visible = xlSheetVeryHidden

    Set EnsureSavedDataSheet = TargetSheet

End Function

Private Function EnsureArchiveSheet( _
    ByVal SheetName As String) As Worksheet

    Dim TargetSheet As Worksheet
    Dim DBWSheet As Worksheet

    Set TargetSheet = FindWorksheet(ThisWorkbook, SheetName)

    If TargetSheet Is Nothing Then
        Set TargetSheet = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets( _
                ThisWorkbook.Worksheets.Count))
        TargetSheet.Name = SheetName
    End If

    Set DBWSheet = FindWorksheet(ThisWorkbook, DBW_SHEET)

    If StrComp(SheetName, READY_TO_CLEAR_SHEET, vbTextCompare) = 0 Then
        'Ready to Clear output layout: required DBW fields and Dispute Summary Report details
        With TargetSheet
            .Cells(1, 1).Value = "Line #"
            .Cells(1, 2).Value = "Activityseq"
            .Cells(1, 3).Value = "Client"
            .Cells(1, 4).Value = "Client Sign On"
            .Cells(1, 5).Value = "Customer Name"
            .Cells(1, 6).Value = "Customer"
            .Cells(1, 7).Value = "Customer Sign On"
            .Cells(1, 8).Value = "Invoice Number"
            .Cells(1, 9).Value = "Receive Date"
            .Cells(1, 10).Value = "Entry Date"
            .Cells(1, 11).Value = "Deduction Date"
            .Cells(1, 12).Value = "Claim type"
            .Cells(1, 13).Value = "Client Reference Number"
            .Cells(1, 14).Value = "Claim Amount"
            .Cells(1, 15).Value = "DBW Group Name"
            .Cells(1, 16).Value = "Count Of DBW Groups For Claim Line"
            .Cells(1, 17).Value = "Performance Start Date"
            .Cells(1, 18).Value = "Performance End Date"
            .Cells(1, 19).Value = "Acosta Event #"
            .Cells(1, 20).Value = "Check Remit"
            .Cells(1, 21).Value = "Disposition"
            .Cells(1, 22).Value = "Processed At"
            .Cells(1, 23).Value = "Processed By"
            .Cells(1, 24).Value = "Record Key"

            .Range("A1:X1").Interior.Pattern = xlSolid
            .Range("A1:X1").Interior.Color = RGB(13, 31, 61)
            .Range("A1:X1").Font.Name = "Calibri"
            .Range("A1:X1").Font.Size = 10
            .Range("A1:X1").Font.Bold = True
            .Range("A1:X1").Font.Color = RGB(255, 255, 255)
            .Range("A1:X1").HorizontalAlignment = xlCenter
            .Range("A1:X1").VerticalAlignment = xlCenter
            .Rows(1).RowHeight = 28
            .Rows(1).WrapText = True

            .Columns("A").ColumnWidth = 8
            .Columns("B").ColumnWidth = 14
            .Columns("C").ColumnWidth = 12
            .Columns("D").ColumnWidth = 16
            .Columns("E").ColumnWidth = 20
            .Columns("F").ColumnWidth = 14
            .Columns("G").ColumnWidth = 18
            .Columns("H").ColumnWidth = 18
            .Columns("I").ColumnWidth = 14
            .Columns("J").ColumnWidth = 14
            .Columns("K").ColumnWidth = 14
            .Columns("L").ColumnWidth = 16
            .Columns("M").ColumnWidth = 22
            .Columns("N").ColumnWidth = 14
            .Columns("O").ColumnWidth = 16
            .Columns("P").ColumnWidth = 14
            .Columns("Q").ColumnWidth = 18
            .Columns("R").ColumnWidth = 18
            .Columns("S").ColumnWidth = 16
            .Columns("T").ColumnWidth = 14
            .Columns("U").ColumnWidth = 16
            .Columns("V").ColumnWidth = 20
            .Columns("W").ColumnWidth = 16
            .Columns("X").ColumnWidth = 24
        End With
    Else
        'Full DBW archive layout for Invalid Line Items
        If Not DBWSheet Is Nothing Then
            TargetSheet.Range( _
                TargetSheet.Cells(1, FIRST_DATA_COLUMN), _
                TargetSheet.Cells(1, LAST_SAVED_COLUMN)).Value = _
            DBWSheet.Range( _
                DBWSheet.Cells(TABLE_HEADER_ROW, FIRST_DATA_COLUMN), _
                DBWSheet.Cells(TABLE_HEADER_ROW, LAST_SAVED_COLUMN)).Value

            DBWSheet.Range( _
                DBWSheet.Cells(TABLE_HEADER_ROW, FIRST_DATA_COLUMN), _
                DBWSheet.Cells(TABLE_HEADER_ROW, LAST_SAVED_COLUMN)).Copy
            TargetSheet.Cells(1, FIRST_DATA_COLUMN).PasteSpecial xlPasteFormats
            Application.CutCopyMode = False
        End If

        TargetSheet.Cells(1, 39).Value = "Disposition"
        TargetSheet.Cells(1, 40).Value = "Disposition Reason"
        TargetSheet.Cells(1, 41).Value = "Processed At"
        TargetSheet.Cells(1, 42).Value = "Processed By"
        TargetSheet.Cells(1, 43).Value = "Record Key"

        TargetSheet.Rows(1).Font.Bold = True
        TargetSheet.Rows(1).WrapText = True
    End If

    Set EnsureArchiveSheet = TargetSheet

End Function

'=========================================================
' LOAD INVOICE FROM READ-ONLY INVOICE REPORT
'=========================================================
Public Sub LoadInvoiceLines( _
    ByVal DestinationSheet As Worksheet, _
    ByVal RequestedInvoice As String)

    Dim SourceWorksheet As Worksheet

    Dim HeaderRow As Long
    Dim LastSourceRow As Long

    Dim InvoiceColumn As Long
    Dim ContractColumn As Long
    Dim ItemUPCColumn As Long
    Dim ItemCodeColumn As Long
    Dim DescriptionColumn As Long
    Dim QuantityColumn As Long
    Dim RateColumn As Long
    Dim TotalColumn As Long
    Dim CaseUPCColumn As Long
    Dim PackColumn As Long
    Dim SizeColumn As Long
    Dim AllowanceColumn As Long
    Dim StartDateColumn As Long
    Dim EndDateColumn As Long
    Dim EventColumn As Long
    Dim PromoColumn As Long

    Dim SourceRow As Long
    Dim OutputRow As Long

    Dim ItemCode As String
    Dim BaseKey As String
    Dim RecordKey As String
    Dim RecordStatus As String

    Dim Occurrences As Object
    Dim OccurrenceNumber As Long

    Dim FoundCount As Long
    Dim VisibleCount As Long

    If DestinationSheet Is Nothing Then

        Err.Raise _
            vbObjectError + 1000, _
            "LoadInvoiceLines", _
            "The DBW worksheet was not supplied."

    End If

    EnsureDBWStorageSheets

    RequestedInvoice = Trim$(RequestedInvoice)

    ClearInvoiceOutput DestinationSheet

    If Len(RequestedInvoice) = 0 Then Exit Sub

    Set SourceWorksheet = RequiredWorksheet( _
                                DestinationSheet.Parent, _
                                SOURCE_SHEET)

    Call RequiredWorksheet( _
        DestinationSheet.Parent, _
        LOOKUP_SHEET)

    HeaderRow = FindHeaderRow(SourceWorksheet)

    If HeaderRow = 0 Then

        Err.Raise _
            vbObjectError + 1001, _
            "LoadInvoiceLines", _
            "The Invoice Report header row was not found."

    End If

    InvoiceColumn = FindColumn( _
        SourceWorksheet, HeaderRow, _
        Array("Invoice Reference", "Invoice Number", "Invoice #"))

    ContractColumn = FindColumn( _
        SourceWorksheet, HeaderRow, _
        Array("Contract#", "Contract #", "Contract Number"))

    ItemUPCColumn = FindColumn( _
        SourceWorksheet, HeaderRow, _
        Array("UPC", "Item UPC", "Item UPC Number"))

    ItemCodeColumn = FindColumn( _
        SourceWorksheet, HeaderRow, _
        Array("Item Code"))

    DescriptionColumn = FindColumn( _
        SourceWorksheet, HeaderRow, _
        Array("Item Description", "Product Description"))

    QuantityColumn = FindColumn( _
        SourceWorksheet, HeaderRow, _
        Array("Quantity", "Qty"))

    RateColumn = FindColumn( _
        SourceWorksheet, HeaderRow, _
        Array("Allowance Rate", "Per Unit Allowance Rate"))

    TotalColumn = FindColumn( _
        SourceWorksheet, HeaderRow, _
        Array("Item Total Amount", "Total"))

    CaseUPCColumn = FindColumn( _
        SourceWorksheet, HeaderRow, _
        Array("Case UPC"))

    PackColumn = FindColumn( _
        SourceWorksheet, HeaderRow, _
        Array("Number of Packs", "Pack"))

    SizeColumn = FindColumn( _
        SourceWorksheet, HeaderRow, _
        Array("Pack Size", "Size"))

    AllowanceColumn = FindColumn( _
        SourceWorksheet, HeaderRow, _
        Array("Allowance Type"))

    StartDateColumn = FindColumn( _
        SourceWorksheet, HeaderRow, _
        Array( _
            "Performance Start Date", _
            "Invoice Performance Start Date"))

    EndDateColumn = FindColumn( _
        SourceWorksheet, HeaderRow, _
        Array( _
            "Performance End Date", _
            "Invoice Performance End Date"))

    'Optional.
    EventColumn = FindColumn( _
        SourceWorksheet, HeaderRow, _
        Array( _
            "Acosta Event #", _
            "Acosta Event Number", _
            "Event #", _
            "Event Number"))

    'Optional.
    PromoColumn = FindColumn( _
        SourceWorksheet, HeaderRow, _
        Array( _
            "Promo ID", _
            "PromoID", _
            "Promotion ID", _
            "PromotionID"))

    RequireColumn InvoiceColumn, "Invoice Reference"
    RequireColumn ContractColumn, "Contract #"
    RequireColumn ItemUPCColumn, "Item UPC"
    RequireColumn ItemCodeColumn, "Item Code"
    RequireColumn DescriptionColumn, "Item Description"
    RequireColumn QuantityColumn, "Quantity"
    RequireColumn RateColumn, "Allowance Rate"
    RequireColumn TotalColumn, "Item Total Amount"
    RequireColumn CaseUPCColumn, "Case UPC"
    RequireColumn PackColumn, "Number of Packs"
    RequireColumn SizeColumn, "Pack Size"
    RequireColumn AllowanceColumn, "Allowance Type"
    RequireColumn StartDateColumn, "Performance Start Date"
    RequireColumn EndDateColumn, "Performance End Date"

    LastSourceRow = SourceWorksheet.Cells( _
                            SourceWorksheet.Rows.Count, _
                            InvoiceColumn).End(xlUp).Row

    Set Occurrences = CreateObject("Scripting.Dictionary")

    OutputRow = FIRST_DATA_ROW

    For SourceRow = HeaderRow + 1 To LastSourceRow

        If InvoiceMatches( _
                ReadCellText(SourceWorksheet.Cells( _
                    SourceRow, InvoiceColumn)), _
                RequestedInvoice) Then

            FoundCount = FoundCount + 1

            ItemCode = ReadCellText( _
                            SourceWorksheet.Cells( _
                                SourceRow, ItemCodeColumn))

            BaseKey = NormalizeKeyPart( _
                          ReadCellText(DestinationSheet.Range("B2"))) & "|" & _
                      NormalizeKeyPart(RequestedInvoice) & "|" & _
                      NormalizeKeyPart(ItemCode)

            If Occurrences.Exists(BaseKey) Then

                OccurrenceNumber = CLng(Occurrences(BaseKey)) + 1
                Occurrences(BaseKey) = OccurrenceNumber

            Else

                OccurrenceNumber = 1
                Occurrences.Add BaseKey, OccurrenceNumber

            End If

            RecordKey = BaseKey & "|" & _
                        Format$(OccurrenceNumber, "0000")

            RecordStatus = GetSavedStatus(RecordKey)

            If StrComp( _
                    RecordStatus, _
                    "CLEARED", _
                    vbTextCompare) <> 0 And _
               StrComp( _
                    RecordStatus, _
                    "READY TO CLEAR", _
                    vbTextCompare) <> 0 And _
               StrComp( _
                    RecordStatus, _
                    "INVALID", _
                    vbTextCompare) <> 0 Then

                If OutputRow > LAST_DATA_ROW Then

                    Err.Raise _
                        vbObjectError + 1002, _
                        "LoadInvoiceLines", _
                        "The invoice has more lines than DBW can hold."

                End If

                WriteBaseInvoiceLine _
                    SourceWorksheet, _
                    SourceRow, _
                    DestinationSheet, _
                    OutputRow, _
                    RequestedInvoice, _
                    ContractColumn, _
                    ItemUPCColumn, _
                    ItemCodeColumn, _
                    DescriptionColumn, _
                    QuantityColumn, _
                    RateColumn, _
                    TotalColumn, _
                    CaseUPCColumn, _
                    PackColumn, _
                    SizeColumn, _
                    AllowanceColumn, _
                    StartDateColumn, _
                    EndDateColumn, _
                    EventColumn, _
                    PromoColumn

                DestinationSheet.Cells( _
                    OutputRow, KEY_COLUMN).NumberFormat = "@"

                DestinationSheet.Cells( _
                    OutputRow, KEY_COLUMN).Value = RecordKey

                DestinationSheet.Cells( _
                    OutputRow, SOURCE_ROW_COLUMN).Value = SourceRow

                'Load the current source values first.
                RefreshFixedInvoiceFields _
                    SourceWorksheet, _
                    SourceRow, _
                    DestinationSheet, _
                    OutputRow

                'Then restore saved user changes for this Activity Sequence.
                'Saved values intentionally take precedence over source values.
                RestoreSavedDBWRow _
                    DestinationSheet, _
                    OutputRow, _
                    RecordKey

                EnsureDBWLookupFormulas _
                    DestinationSheet, _
                    OutputRow

                PopulateDBWLineActions _
                    DestinationSheet, _
                    OutputRow

                'Write the auto-incremented line number in col A.
                DestinationSheet.Cells(OutputRow, COL_LINE_NUMBER).Value = VisibleCount + 1

                VisibleCount = VisibleCount + 1
                OutputRow = OutputRow + 1

            End If

        End If

    Next SourceRow

    If FoundCount = 0 Then

        Err.Raise _
            vbObjectError + 1003, _
            "LoadInvoiceLines", _
            "Invoice '" & RequestedInvoice & _
            "' was not found in Invoice Report."

    End If

    DestinationSheet.Columns(KEY_COLUMN).Hidden = True
    DestinationSheet.Columns(SOURCE_ROW_COLUMN).Hidden = True

    Application.StatusBar = _
        CStr(VisibleCount) & " active line(s) loaded."

End Sub

Private Sub RefreshFixedInvoiceFields( _
    ByVal SourceWorksheet As Worksheet, _
    ByVal SourceRow As Long, _
    ByVal DestinationSheet As Worksheet, _
    ByVal DestinationRow As Long)

    If SourceWorksheet Is Nothing Then Exit Sub
    If DestinationSheet Is Nothing Then Exit Sub
    If SourceRow < 2 Then Exit Sub

    CopyValue SourceWorksheet.Cells(SourceRow, SOURCE_COL_PACK), _
        DestinationSheet.Cells(DestinationRow, COL_PACK)
    CopyValue SourceWorksheet.Cells(SourceRow, SOURCE_COL_SIZE), _
        DestinationSheet.Cells(DestinationRow, COL_SIZE)
    CopyValue SourceWorksheet.Cells(SourceRow, SOURCE_COL_UNIT_RATE), _
        DestinationSheet.Cells(DestinationRow, COL_RATE)
    CopyValue SourceWorksheet.Cells(SourceRow, SOURCE_COL_QUANTITY), _
        DestinationSheet.Cells(DestinationRow, COL_QUANTITY)
    CopyValue SourceWorksheet.Cells(SourceRow, SOURCE_COL_TOTAL), _
        DestinationSheet.Cells(DestinationRow, COL_TOTAL)
    CopyValue SourceWorksheet.Cells(SourceRow, SOURCE_COL_ALLOWANCE_TYPE), _
        DestinationSheet.Cells(DestinationRow, COL_ALLOWANCE)
    CopyDate SourceWorksheet.Cells(SourceRow, SOURCE_COL_START_DATE), _
        DestinationSheet.Cells(DestinationRow, COL_START_DATE)
    CopyDate SourceWorksheet.Cells(SourceRow, SOURCE_COL_END_DATE), _
        DestinationSheet.Cells(DestinationRow, COL_END_DATE)

End Sub

Public Sub RefreshAllFixedInvoiceFields()

    Dim DestinationSheet As Worksheet
    Dim SourceWorksheet As Worksheet
    Dim CurrentRow As Long
    Dim SourceRow As Long
    Dim LastDBWRow As Long

    Set DestinationSheet = RequiredWorksheet(ThisWorkbook, DBW_SHEET)
    Set SourceWorksheet = RequiredWorksheet(ThisWorkbook, SOURCE_SHEET)

    LastDBWRow = DestinationSheet.Cells( _
        DestinationSheet.Rows.Count, COL_INVOICE).End(xlUp).Row

    For CurrentRow = FIRST_DATA_ROW To LastDBWRow
        SourceRow = CLng(Val(DestinationSheet.Cells( _
            CurrentRow, SOURCE_ROW_COLUMN).Value2))

        If SourceRow >= 2 Then
            RefreshFixedInvoiceFields _
                SourceWorksheet, SourceRow, _
                DestinationSheet, CurrentRow
        End If
    Next CurrentRow

End Sub

'=========================================================
' WRITE BASE SOURCE INFORMATION
'=========================================================
Private Sub WriteBaseInvoiceLine( _
    ByVal SourceWorksheet As Worksheet, _
    ByVal SourceRow As Long, _
    ByVal DestinationSheet As Worksheet, _
    ByVal OutputRow As Long, _
    ByVal InvoiceNumber As String, _
    ByVal ContractColumn As Long, _
    ByVal ItemUPCColumn As Long, _
    ByVal ItemCodeColumn As Long, _
    ByVal DescriptionColumn As Long, _
    ByVal QuantityColumn As Long, _
    ByVal RateColumn As Long, _
    ByVal TotalColumn As Long, _
    ByVal CaseUPCColumn As Long, _
    ByVal PackColumn As Long, _
    ByVal SizeColumn As Long, _
    ByVal AllowanceColumn As Long, _
    ByVal StartDateColumn As Long, _
    ByVal EndDateColumn As Long, _
    ByVal EventColumn As Long, _
    ByVal PromoColumn As Long)

    Dim CaseUPC As String
    Dim ItemUPC As String

    DestinationSheet.Range( _
        DestinationSheet.Cells( _
            OutputRow, FIRST_DATA_COLUMN), _
        DestinationSheet.Cells( _
            OutputRow, SOURCE_ROW_COLUMN)).ClearContents

    WriteText _
        DestinationSheet.Cells( _
            OutputRow, COL_INVOICE), _
        InvoiceNumber

    WriteText _
        DestinationSheet.Cells( _
            OutputRow, COL_ITEM_CODE), _
        ReadCellText(SourceWorksheet.Cells( _
            SourceRow, ItemCodeColumn))

    CaseUPC = ExtractDigits( _
        SourceWorksheet.Cells(SourceRow, CaseUPCColumn))

    If Len(CaseUPC) = 10 Then

        WriteText _
            DestinationSheet.Cells( _
                OutputRow, COL_CASE_UPC_10), _
            CaseUPC

    ElseIf Len(CaseUPC) = 5 Then

        WriteText _
            DestinationSheet.Cells( _
                OutputRow, COL_CASE_UPC_5), _
            CaseUPC

    End If

    ItemUPC = ExtractDigits( _
        SourceWorksheet.Cells(SourceRow, ItemUPCColumn))

    If Len(ItemUPC) = 10 Then

        WriteText _
            DestinationSheet.Cells( _
                OutputRow, COL_ITEM_UPC_10), _
            ItemUPC

    ElseIf Len(ItemUPC) = 5 Then

        WriteText _
            DestinationSheet.Cells( _
                OutputRow, COL_ITEM_UPC_5), _
            ItemUPC

    End If

    CopyValue _
        SourceWorksheet.Cells(SourceRow, DescriptionColumn), _
        DestinationSheet.Cells(OutputRow, COL_DESCRIPTION)

    CopyValue _
        SourceWorksheet.Cells(SourceRow, PackColumn), _
        DestinationSheet.Cells(OutputRow, COL_PACK)

    CopyValue _
        SourceWorksheet.Cells(SourceRow, SizeColumn), _
        DestinationSheet.Cells(OutputRow, COL_SIZE)

    CopyValue _
        SourceWorksheet.Cells(SourceRow, RateColumn), _
        DestinationSheet.Cells(OutputRow, COL_RATE)

    CopyValue _
        SourceWorksheet.Cells(SourceRow, QuantityColumn), _
        DestinationSheet.Cells(OutputRow, COL_QUANTITY)

    CopyValue _
        SourceWorksheet.Cells(SourceRow, TotalColumn), _
        DestinationSheet.Cells(OutputRow, COL_TOTAL)

    CopyValue _
        SourceWorksheet.Cells(SourceRow, AllowanceColumn), _
        DestinationSheet.Cells(OutputRow, COL_ALLOWANCE)

    CopyDate _
        SourceWorksheet.Cells(SourceRow, StartDateColumn), _
        DestinationSheet.Cells(OutputRow, COL_START_DATE)

    CopyDate _
        SourceWorksheet.Cells(SourceRow, EndDateColumn), _
        DestinationSheet.Cells(OutputRow, COL_END_DATE)

    WriteText _
        DestinationSheet.Cells(OutputRow, COL_CONTRACT), _
        ReadCellText(SourceWorksheet.Cells( _
            SourceRow, ContractColumn))

    If EventColumn > 0 Then

        WriteText _
            DestinationSheet.Cells( _
                OutputRow, COL_ACOSTA_EVENT), _
            ReadCellText(SourceWorksheet.Cells( _
                SourceRow, EventColumn))

    End If

    If PromoColumn > 0 Then

        WriteText _
            DestinationSheet.Cells( _
                OutputRow, COL_PROMO_ID), _
            ReadCellText(SourceWorksheet.Cells( _
                SourceRow, PromoColumn))

    End If

End Sub

'=========================================================
' SAVE ONE ACTIVE DBW ROW
'=========================================================
Public Sub SaveDBWRow( _
    ByVal DestinationSheet As Worksheet, _
    ByVal DestinationRow As Long)

    Dim SavedSheet As Worksheet
    Dim RecordKey As String
    Dim SavedRow As Long
    Dim UserName As String

    If DestinationSheet Is Nothing Then Exit Sub

    If DestinationRow < FIRST_DATA_ROW Or _
            DestinationRow > LAST_DATA_ROW Then

        Exit Sub

    End If

    If Len(ReadCellText(DestinationSheet.Cells( _
            DestinationRow, COL_INVOICE))) = 0 Then

        Exit Sub

    End If

    RecordKey = ReadCellText( _
        DestinationSheet.Cells( _
            DestinationRow, KEY_COLUMN))

    If Len(RecordKey) = 0 Then Exit Sub

    Set SavedSheet = EnsureSavedDataSheet()

    SavedRow = FindSavedRow(SavedSheet, RecordKey)

    If SavedRow = 0 Then
        SavedRow = NextUsedRow(SavedSheet)
    End If

    UserName = CurrentUserName()

    SavedSheet.Cells(SavedRow, SAVE_KEY).NumberFormat = "@"
    SavedSheet.Cells(SavedRow, SAVE_KEY).Value = RecordKey
    SavedSheet.Cells(SavedRow, SAVE_STATUS).Value = "ACTIVE"
    SavedSheet.Cells(SavedRow, SAVE_UPDATED_AT).Value = Now

    SavedSheet.Cells( _
        SavedRow, SAVE_UPDATED_AT).NumberFormat = _
        "yyyy-mm-dd hh:mm:ss"

    SavedSheet.Cells(SavedRow, SAVE_UPDATED_BY).Value = UserName

    SavedSheet.Cells( _
        SavedRow, SAVE_DATA_START).Resize( _
            1, LAST_SAVED_COLUMN).Value = _
        DestinationSheet.Cells( _
            DestinationRow, FIRST_DATA_COLUMN).Resize( _
                1, LAST_SAVED_COLUMN).Value

End Sub

'=========================================================
' RESTORE SAVED DBW ROW
'=========================================================
Private Sub RestoreSavedDBWRow( _
    ByVal DestinationSheet As Worksheet, _
    ByVal DestinationRow As Long, _
    ByVal RecordKey As String)

    Dim SavedSheet As Worksheet
    Dim SavedRow As Long
    Dim SavedStatus As String

    Set SavedSheet = EnsureSavedDataSheet()

    SavedRow = FindSavedRow(SavedSheet, RecordKey)

    If SavedRow = 0 Then Exit Sub

    SavedStatus = Trim$(CStr( _
        SavedSheet.Cells( _
            SavedRow, SAVE_STATUS).Value2))

    If StrComp( _
            SavedStatus, _
            "ACTIVE", _
            vbTextCompare) <> 0 Then

        Exit Sub

    End If

    DestinationSheet.Cells( _
        DestinationRow, FIRST_DATA_COLUMN).Resize( _
            1, LAST_SAVED_COLUMN).Value = _
        SavedSheet.Cells( _
            SavedRow, SAVE_DATA_START).Resize( _
                1, LAST_SAVED_COLUMN).Value

End Sub

Private Function GetSavedStatus( _
    ByVal RecordKey As String) As String

    Dim SavedSheet As Worksheet
    Dim SavedRow As Long

    Set SavedSheet = EnsureSavedDataSheet()

    SavedRow = FindSavedRow(SavedSheet, RecordKey)

    If SavedRow = 0 Then

        GetSavedStatus = "ACTIVE"

    Else

        GetSavedStatus = Trim$(CStr( _
            SavedSheet.Cells( _
                SavedRow, SAVE_STATUS).Value2))

        If Len(GetSavedStatus) = 0 Then
            GetSavedStatus = "ACTIVE"
        End If

    End If

End Function

Private Function FindSavedRow( _
    ByVal SavedSheet As Worksheet, _
    ByVal RecordKey As String) As Long

    Dim FoundCell As Range

    Set FoundCell = SavedSheet.Columns(SAVE_KEY).Find( _
                        What:=RecordKey, _
                        After:=SavedSheet.Cells(1, SAVE_KEY), _
                        LookIn:=xlValues, _
                        LookAt:=xlWhole, _
                        SearchOrder:=xlByRows, _
                        SearchDirection:=xlNext, _
                        MatchCase:=False)

    If Not FoundCell Is Nothing Then
        FindSavedRow = FoundCell.Row
    End If

End Function

'=========================================================
' CHECKBOX TOGGLE (called from Worksheet_BeforeDoubleClick)
'=========================================================
Public Sub ToggleDBWCheckbox( _
    ByVal DestinationSheet As Worksheet, _
    ByVal SelectedRow As Long, _
    ByVal ColumnNumber As Long)

    Dim CurrentValue As String
    Dim IsChecked As Boolean

    If DestinationSheet Is Nothing Then Exit Sub

    If SelectedRow < FIRST_DATA_ROW Or SelectedRow > LAST_DATA_ROW Then Exit Sub

    'Only toggle if the cell actually contains a checkbox character.
    CurrentValue = Trim$(CStr( _
        DestinationSheet.Cells(SelectedRow, ColumnNumber).Value2))

    If CurrentValue <> Chr(9744) And CurrentValue <> Chr(9745) Then Exit Sub

    IsChecked = (CurrentValue = Chr(9745))
    FormatCheckboxCell _
        DestinationSheet.Cells(SelectedRow, ColumnNumber), _
        Not IsChecked

End Sub

'=========================================================
' ACTION CELLS
'=========================================================
Public Sub PopulateDBWLineActions( _
    ByVal DestinationSheet As Worksheet, _
    ByVal DestinationRow As Long)

    Dim InvoiceNumber As String
    Dim PromoID As String

    If DestinationSheet Is Nothing Then Exit Sub

    If DestinationRow < FIRST_DATA_ROW Or _
            DestinationRow > LAST_DATA_ROW Then

        Exit Sub

    End If

    ClearActionCells DestinationSheet, DestinationRow

    InvoiceNumber = ReadCellText( _
        DestinationSheet.Cells( _
            DestinationRow, COL_INVOICE))

    If Len(InvoiceNumber) = 0 Then Exit Sub

    PromoID = ReadCellText( _
        DestinationSheet.Cells( _
            DestinationRow, COL_PROMO_ID))

    'Ready to Clear checkbox — only enabled when a Promo ID exists.
    If Len(PromoID) > 0 Then
        FormatCheckboxCell _
            DestinationSheet.Cells(DestinationRow, CLEAR_COLUMN), _
            False
    End If

    'Invalid checkbox — always available.
    FormatCheckboxCell _
        DestinationSheet.Cells(DestinationRow, INVALID_COLUMN), _
        False

End Sub

Public Sub RefreshAllDBWLineActions( _
    ByVal DestinationSheet As Worksheet)

    Dim CurrentRow As Long
    Dim LastPopulatedRow As Long

    If DestinationSheet Is Nothing Then Exit Sub

    With DestinationSheet.Range( _
            DestinationSheet.Cells( _
                FIRST_DATA_ROW, CLEAR_COLUMN), _
            DestinationSheet.Cells( _
                LAST_DATA_ROW, INVALID_COLUMN))

        .ClearContents
        .Interior.Pattern = xlNone
        .Font.Bold = False
        .Font.ColorIndex = xlAutomatic

    End With

    LastPopulatedRow = DestinationSheet.Cells( _
                                DestinationSheet.Rows.Count, _
                                COL_INVOICE).End(xlUp).Row

    If LastPopulatedRow >= FIRST_DATA_ROW Then

        If LastPopulatedRow > LAST_DATA_ROW Then
            LastPopulatedRow = LAST_DATA_ROW
        End If

        For CurrentRow = FIRST_DATA_ROW To LastPopulatedRow

            PopulateDBWLineActions _
                DestinationSheet, _
                CurrentRow

        Next CurrentRow

    End If

    DestinationSheet.Columns(KEY_COLUMN).Hidden = True
    DestinationSheet.Columns(SOURCE_ROW_COLUMN).Hidden = True

End Sub

Private Sub FormatCheckboxCell( _
    ByVal TargetCell As Range, _
    ByVal IsChecked As Boolean)

    With TargetCell
        .NumberFormat = "General"
        .Value = IIf(IsChecked, Chr(9745), Chr(9744))
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        On Error Resume Next
        .Font.Name = "Arial Unicode MS"
        If Err.Number <> 0 Then
            Err.Clear
            .Font.Name = "Calibri"
        End If
        On Error GoTo 0
        .Font.Size = 13
        .Font.Bold = False
        .Font.Color = IIf(IsChecked, RGB(0, 112, 0), RGB(80, 80, 80))
        .Interior.Pattern = xlNone
        .Borders.LineStyle = xlNone
    End With

End Sub

Private Sub ClearActionCells( _
    ByVal DestinationSheet As Worksheet, _
    ByVal DestinationRow As Long)

    With DestinationSheet.Range( _
            DestinationSheet.Cells( _
                DestinationRow, CLEAR_COLUMN), _
            DestinationSheet.Cells( _
                DestinationRow, INVALID_COLUMN))

        .ClearContents
        .Interior.Pattern = xlNone
        .Font.Name = "Calibri"
        .Font.Size = 9
        .Font.Bold = False
        .Font.ColorIndex = xlAutomatic

    End With

End Sub

'=========================================================
' PROCESS CLEAR OR INVALID
'=========================================================
Public Sub ProcessDBWLineDisposition( _
    ByVal DestinationSheet As Worksheet, _
    ByVal SelectedRow As Long, _
    ByVal RequestedAction As String)

    Dim StatusValue As String
    Dim ArchiveSheetName As String
    Dim Reason As String
    Dim ReasonResponse As Variant
    Dim PromoID As String
    Dim UserChoice As VbMsgBoxResult

    Dim OriginalEvents As Boolean
    Dim OriginalScreenUpdating As Boolean
    Dim SettingsCaptured As Boolean

    Dim ErrorNumber As Long
    Dim ErrorDescription As String

    On Error GoTo ErrorHandler

    If DestinationSheet Is Nothing Then Exit Sub

    If SelectedRow < FIRST_DATA_ROW Or _
            SelectedRow > LAST_DATA_ROW Then

        Exit Sub

    End If

    Select Case UCase$(Trim$(RequestedAction))

        Case "READY TO CLEAR", "READY_TO_CLEAR", "CLEAR", "CLEARED"

            StatusValue = "READY TO CLEAR"
            ArchiveSheetName = READY_TO_CLEAR_SHEET

            PromoID = ReadCellText( _
                DestinationSheet.Cells( _
                    SelectedRow, COL_PROMO_ID))

            If Len(PromoID) = 0 Then

                MsgBox _
                    "A Promo ID is required before marking ready to clear.", _
                    vbExclamation, _
                    "Promo ID Required"

                Exit Sub

            End If

        Case "INVALID"

            StatusValue = "INVALID"
            ArchiveSheetName = INVALID_SHEET

            ReasonResponse = Application.InputBox( _
                Prompt:= _
                    "Enter the reason this line is invalid.", _
                Title:= _
                    "Invalid Line Item Reason", _
                Type:=2)

            If VarType(ReasonResponse) = vbBoolean Then
                If ReasonResponse = False Then Exit Sub
            End If

            Reason = Trim$(CStr(ReasonResponse))

            If Len(Reason) = 0 Then

                MsgBox _
                    "An invalid reason is required.", _
                    vbExclamation, _
                    "Reason Required"

                Exit Sub

            End If

        Case Else

            Err.Raise _
                vbObjectError + 1200, _
                "ProcessDBWLineDisposition", _
                "The action must be CLEAR or INVALID."

    End Select

    UserChoice = MsgBox( _
        IIf(StatusValue = "READY TO CLEAR" Or StatusValue = "CLEARED", _
            "Move to Ready to Clear", _
            "Mark invalid") & _
        " this DBW line?" & _
        vbCrLf & vbCrLf & _
        "Invoice: " & _
        ReadCellText(DestinationSheet.Cells( _
            SelectedRow, COL_INVOICE)) & vbCrLf & _
        "Item Code: " & _
        ReadCellText(DestinationSheet.Cells( _
            SelectedRow, COL_ITEM_CODE)) & vbCrLf & _
        "Promo ID: " & _
        ReadCellText(DestinationSheet.Cells( _
            SelectedRow, COL_PROMO_ID)) & _
        vbCrLf & vbCrLf & _
        "Invoice Report will not be changed.", _
        vbQuestion + vbYesNo + vbDefaultButton2, _
        "Confirm Action")

    If UserChoice <> vbYes Then Exit Sub

    OriginalEvents = Application.EnableEvents
    OriginalScreenUpdating = Application.ScreenUpdating
    SettingsCaptured = True

    Application.EnableEvents = False
    Application.ScreenUpdating = False

    SaveDBWRow DestinationSheet, SelectedRow

    ArchiveDBWRow _
        DestinationSheet, _
        SelectedRow, _
        ArchiveSheetName, _
        StatusValue, _
        Reason

    UpdateSavedStatus _
        ReadCellText(DestinationSheet.Cells( _
            SelectedRow, KEY_COLUMN)), _
        StatusValue

    DestinationSheet.Range( _
        DestinationSheet.Cells( _
            SelectedRow, FIRST_DATA_COLUMN), _
        DestinationSheet.Cells( _
            SelectedRow, SOURCE_ROW_COLUMN)).Delete _
                Shift:=xlUp

SafeExit:

    On Error Resume Next

    If SettingsCaptured Then

        Application.EnableEvents = OriginalEvents
        Application.ScreenUpdating = OriginalScreenUpdating

    Else

        Application.EnableEvents = True
        Application.ScreenUpdating = True

    End If

    RefreshAllDBWLineActions DestinationSheet

    On Error GoTo 0

    If ErrorNumber = 0 Then

        MsgBox _
            "The DBW line was archived to " & _
            READY_TO_CLEAR_SHEET & "." & vbCrLf & _
            "The archive sheet now shows the exact DBW template data in columns A:AL." & _
            vbCrLf & "Invoice Report was not changed.", _
            vbInformation, _
            "Action Complete"

    End If

    Exit Sub

ErrorHandler:

    ErrorNumber = Err.Number
    ErrorDescription = Err.Description

    On Error Resume Next

    If SettingsCaptured Then

        Application.EnableEvents = OriginalEvents
        Application.ScreenUpdating = OriginalScreenUpdating

    Else

        Application.EnableEvents = True
        Application.ScreenUpdating = True

    End If

    On Error GoTo 0

    MsgBox _
        "The DBW line could not be processed." & _
        vbCrLf & vbCrLf & _
        "Error " & ErrorNumber & ": " & ErrorDescription, _
        vbCritical, _
        "Action Error"

End Sub

Private Function FindDisputeSummaryRow( _
    ByVal LookupSheet As Worksheet, _
    ByVal ActivitySequence As String, _
    ByVal InvoiceReference As String) As Long

    Dim HeaderRow As Long
    Dim LastRow As Long
    Dim ActivityCol As Long
    Dim InvoiceCol As Long
    Dim CurrentRow As Long
    Dim NormActivity As String
    Dim NormInvoice As String

    If LookupSheet Is Nothing Then Exit Function

    HeaderRow = 1
    NormActivity = NormalizeKeyPart(ActivitySequence)
    NormInvoice = NormalizeKeyPart(InvoiceReference)

    ActivityCol = FindColumn(LookupSheet, HeaderRow, _
        Array("Activityseq", "Activity Seq", "Activity Sequence", "ActivitySeq"))

    InvoiceCol = FindColumn(LookupSheet, HeaderRow, _
        Array("ClientCustDeductionRef", "Client Customer Deduction Ref", "Invoice Reference", "Invoice #"))

    If ActivityCol > 0 And Len(NormActivity) > 0 Then
        LastRow = LookupSheet.Cells(LookupSheet.Rows.Count, ActivityCol).End(xlUp).Row
        For CurrentRow = HeaderRow + 1 To LastRow
            If StrComp(NormalizeKeyPart(ReadCellText(LookupSheet.Cells(CurrentRow, ActivityCol))), _
                       NormActivity, vbTextCompare) = 0 Then
                FindDisputeSummaryRow = CurrentRow
                Exit Function
            End If
        Next CurrentRow
    End If

    If InvoiceCol > 0 And Len(NormInvoice) > 0 Then
        LastRow = LookupSheet.Cells(LookupSheet.Rows.Count, InvoiceCol).End(xlUp).Row
        For CurrentRow = HeaderRow + 1 To LastRow
            If StrComp(NormalizeKeyPart(ReadCellText(LookupSheet.Cells(CurrentRow, InvoiceCol))), _
                       NormInvoice, vbTextCompare) = 0 Then
                FindDisputeSummaryRow = CurrentRow
                Exit Function
            End If
        Next CurrentRow
    End If

End Function

Private Function CountDBWGroupsForEvent( _
    ByVal DBWSheet As Worksheet, _
    ByVal EventNumber As String) As Long

    Dim CurrentRow As Long
    Dim LastRow As Long
    Dim DistinctGroups As Object
    Dim RowEvent As String
    Dim GroupName As String

    Set DistinctGroups = CreateObject("Scripting.Dictionary")
    EventNumber = Trim$(EventNumber)

    LastRow = DBWSheet.Cells(DBWSheet.Rows.Count, COL_INVOICE).End(xlUp).Row
    If LastRow > LAST_DATA_ROW Then LastRow = LAST_DATA_ROW

    For CurrentRow = FIRST_DATA_ROW To LastRow
        If Len(ReadCellText(DBWSheet.Cells(CurrentRow, COL_INVOICE))) > 0 Then
            RowEvent = Trim$(ReadCellText(DBWSheet.Cells(CurrentRow, COL_ACOSTA_EVENT)))
            If Len(EventNumber) = 0 Or StrComp(RowEvent, EventNumber, vbTextCompare) = 0 Then
                GroupName = Trim$(ReadCellText(DBWSheet.Cells(CurrentRow, COL_DBW_GROUP)))
                If Len(GroupName) > 0 And StrComp(GroupName, PPG_NO_MATCH_VALUE, vbTextCompare) <> 0 Then
                    If Not DistinctGroups.Exists(UCase$(GroupName)) Then
                        DistinctGroups.Add UCase$(GroupName), True
                    End If
                End If
            End If
        End If
    Next CurrentRow

    If DistinctGroups.Count = 0 Then
        CountDBWGroupsForEvent = 1
    Else
        CountDBWGroupsForEvent = DistinctGroups.Count
    End If

End Function

Private Sub ArchiveDBWRow( _
    ByVal DestinationSheet As Worksheet, _
    ByVal SelectedRow As Long, _
    ByVal ArchiveSheetName As String, _
    ByVal StatusValue As String, _
    ByVal Reason As String)

    Dim ArchiveSheet As Worksheet
    Dim ArchiveRow As Long

    Set ArchiveSheet = EnsureArchiveSheet(ArchiveSheetName)
    ArchiveRow = NextUsedRow(ArchiveSheet)

    If StrComp(ArchiveSheetName, READY_TO_CLEAR_SHEET, vbTextCompare) = 0 Then
        Dim LookupSheet As Worksheet
        Dim DisputeRow As Long
        Dim ActivitySeq As String
        Dim InvoiceRef As String

        Dim Col_Activityseq As Long
        Dim Col_CustomerCode As Long
        Dim Col_ActivityDate As Long
        Dim Col_DeductionDate As Long
        Dim Col_ClientCustomer As Long
        Dim Col_ClientCustomerCode As Long
        Dim Col_PromotionType As Long
        Dim Col_ClientDeductionRef As Long
        Dim Col_DeductionAmt As Long

        ActivitySeq = ReadCellText(DestinationSheet.Range("B2"))
        InvoiceRef = ReadCellText(DestinationSheet.Cells(SelectedRow, COL_INVOICE))

        Set LookupSheet = FindWorksheet(DestinationSheet.Parent, LOOKUP_SHEET)
        If Not LookupSheet Is Nothing Then
            DisputeRow = FindDisputeSummaryRow(LookupSheet, ActivitySeq, InvoiceRef)
            If DisputeRow > 0 Then
                Col_Activityseq = FindColumn(LookupSheet, 1, _
                    Array("Activityseq", "Activity Seq", "Activity Sequence", "ActivitySeq"))
                Col_CustomerCode = FindColumn(LookupSheet, 1, _
                    Array("CustomerCode", "Customer Code", "Client Code", "Client"))
                Col_ActivityDate = FindColumn(LookupSheet, 1, _
                    Array("ActivityDate", "Activity Date", "Receive Date", "Entry Date"))
                Col_DeductionDate = FindColumn(LookupSheet, 1, _
                    Array("DeductionDate", "Deduction Date"))
                Col_ClientCustomer = FindColumn(LookupSheet, 1, _
                    Array("ClientCustomer", "Client Customer", "Customer Name"))
                Col_ClientCustomerCode = FindColumn(LookupSheet, 1, _
                    Array("ClientCustomerCode", "Client Customer Code", "Customer"))
                Col_PromotionType = FindColumn(LookupSheet, 1, _
                    Array("PromotionType", "Promotion Type", "Claim Type", "ClaimType"))
                Col_ClientDeductionRef = FindColumn(LookupSheet, 1, _
                    Array("ClientDeductionRef", "Client Deduction Ref", "Client Reference Number", "Client Reference"))
                Col_DeductionAmt = FindColumn(LookupSheet, 1, _
                    Array("DeductionAmtOutstanding", "Deduction Amt Outstanding", "Claim Amount", "DisputeAmount", "Dispute Amount"))
            End If
        End If

        '1. Line #
        ArchiveSheet.Cells(ArchiveRow, 1).Value = DestinationSheet.Cells(SelectedRow, COL_LINE_NUMBER).Value

        '2. Activityseq
        If DisputeRow > 0 And Col_Activityseq > 0 Then
            WriteText ArchiveSheet.Cells(ArchiveRow, 2), ReadCellText(LookupSheet.Cells(DisputeRow, Col_Activityseq))
        Else
            WriteText ArchiveSheet.Cells(ArchiveRow, 2), ActivitySeq
        End If

        '3. Client (CustomerCode)
        If DisputeRow > 0 And Col_CustomerCode > 0 Then
            WriteText ArchiveSheet.Cells(ArchiveRow, 3), ReadCellText(LookupSheet.Cells(DisputeRow, Col_CustomerCode))
        End If

        '4. Client Sign On
        ArchiveSheet.Cells(ArchiveRow, 4).Value = DestinationSheet.Cells(SelectedRow, COL_CLIENT).Value

        '5. Customer Name (ClientCustomer)
        If DisputeRow > 0 And Col_ClientCustomer > 0 Then
            WriteText ArchiveSheet.Cells(ArchiveRow, 5), ReadCellText(LookupSheet.Cells(DisputeRow, Col_ClientCustomer))
        End If

        '6. Customer (ClientCustomerCode)
        If DisputeRow > 0 And Col_ClientCustomerCode > 0 Then
            WriteText ArchiveSheet.Cells(ArchiveRow, 6), ReadCellText(LookupSheet.Cells(DisputeRow, Col_ClientCustomerCode))
        End If

        '7. Customer Sign On
        ArchiveSheet.Cells(ArchiveRow, 7).Value = DestinationSheet.Cells(SelectedRow, COL_CUSTOMER).Value

        '8. Invoice Number
        ArchiveSheet.Cells(ArchiveRow, 8).NumberFormat = "@"
        ArchiveSheet.Cells(ArchiveRow, 8).Value = DestinationSheet.Cells(SelectedRow, COL_INVOICE).Value

        '9. Receive Date (ActivityDate)
        If DisputeRow > 0 And Col_ActivityDate > 0 Then
            CopyDate LookupSheet.Cells(DisputeRow, Col_ActivityDate), ArchiveSheet.Cells(ArchiveRow, 9)
        End If

        '10. Entry Date (ActivityDate)
        If DisputeRow > 0 And Col_ActivityDate > 0 Then
            CopyDate LookupSheet.Cells(DisputeRow, Col_ActivityDate), ArchiveSheet.Cells(ArchiveRow, 10)
        End If

        '11. Deduction Date (DeductionDate)
        If DisputeRow > 0 And Col_DeductionDate > 0 Then
            CopyDate LookupSheet.Cells(DisputeRow, Col_DeductionDate), ArchiveSheet.Cells(ArchiveRow, 11)
        End If

        '12. Claim type (PromotionType)
        If DisputeRow > 0 And Col_PromotionType > 0 Then
            WriteText ArchiveSheet.Cells(ArchiveRow, 12), ReadCellText(LookupSheet.Cells(DisputeRow, Col_PromotionType))
        Else
            WriteText ArchiveSheet.Cells(ArchiveRow, 12), ReadCellText(DestinationSheet.Range("E3"))
        End If

        '13. Client Reference Number (ClientDeductionRef)
        If DisputeRow > 0 And Col_ClientDeductionRef > 0 Then
            WriteText ArchiveSheet.Cells(ArchiveRow, 13), ReadCellText(LookupSheet.Cells(DisputeRow, Col_ClientDeductionRef))
        Else
            WriteText ArchiveSheet.Cells(ArchiveRow, 13), ReadCellText(DestinationSheet.Range("B4"))
        End If

        '14. Claim Amount (Item Total Amount from Invoice Report / DBW COL_TOTAL)
        CopyValue DestinationSheet.Cells(SelectedRow, COL_TOTAL), ArchiveSheet.Cells(ArchiveRow, 14)
        ArchiveSheet.Cells(ArchiveRow, 14).NumberFormat = "#,##0.00"

        Dim EventNum As String
        Dim GroupCount As Long

        EventNum = ReadCellText(DestinationSheet.Cells(SelectedRow, COL_ACOSTA_EVENT))
        GroupCount = CountDBWGroupsForEvent(DestinationSheet, EventNum)

        '15. DBW Group Name
        ArchiveSheet.Cells(ArchiveRow, 15).Value = DestinationSheet.Cells(SelectedRow, COL_DBW_GROUP).Value

        '16. Count Of DBW Groups For Claim Line
        ArchiveSheet.Cells(ArchiveRow, 16).Value = GroupCount

        '17. Performance Start Date
        CopyDate DestinationSheet.Cells(SelectedRow, COL_CONTRACT_START_DATE), ArchiveSheet.Cells(ArchiveRow, 17)

        '18. Performance End Date
        CopyDate DestinationSheet.Cells(SelectedRow, COL_CONTRACT_END_DATE), ArchiveSheet.Cells(ArchiveRow, 18)

        '19. Acosta Event #
        ArchiveSheet.Cells(ArchiveRow, 19).Value = DestinationSheet.Cells(SelectedRow, COL_ACOSTA_EVENT).Value

        '20. Check Remit
        ArchiveSheet.Cells(ArchiveRow, 20).Value = DestinationSheet.Cells(SelectedRow, COL_CHECK_REMIT).Value

        '21. Disposition
        ArchiveSheet.Cells(ArchiveRow, 21).Value = StatusValue

        '22. Processed At
        ArchiveSheet.Cells(ArchiveRow, 22).Value = Now
        ArchiveSheet.Cells(ArchiveRow, 22).NumberFormat = "yyyy-mm-dd hh:mm:ss"

        '23. Processed By
        ArchiveSheet.Cells(ArchiveRow, 23).Value = CurrentUserName()

        '24. Record Key
        ArchiveSheet.Cells(ArchiveRow, 24).NumberFormat = "@"
        ArchiveSheet.Cells(ArchiveRow, 24).Value = _
            ReadCellText(DestinationSheet.Cells(SelectedRow, KEY_COLUMN))

        With ArchiveSheet.Range(ArchiveSheet.Cells(ArchiveRow, 1), ArchiveSheet.Cells(ArchiveRow, 24))
            .Font.Name = "Calibri"
            .Font.Size = 9
            .Interior.Pattern = xlSolid
            If ArchiveRow Mod 2 = 0 Then
                .Interior.Color = RGB(255, 255, 255)
            Else
                .Interior.Color = RGB(221, 235, 247)
            End If
            .Borders(xlInsideHorizontal).LineStyle = xlContinuous
            .Borders(xlInsideHorizontal).Color = RGB(189, 215, 238)
            .Borders(xlInsideHorizontal).Weight = xlHairline
        End With

        If StrComp(CStr(ArchiveSheet.Cells(ArchiveRow, 21).Value2), _
                StatusValue, vbTextCompare) <> 0 Then
            Err.Raise vbObjectError + 1201, "ArchiveDBWRow", _
                "The archive record could not be verified."
        End If
    Else
        'Copy the exact visible DBW template data in the same A:AL order.
        ArchiveSheet.Range( _
            ArchiveSheet.Cells(ArchiveRow, FIRST_DATA_COLUMN), _
            ArchiveSheet.Cells(ArchiveRow, LAST_SAVED_COLUMN)).Value = _
        DestinationSheet.Range( _
            DestinationSheet.Cells(SelectedRow, FIRST_DATA_COLUMN), _
            DestinationSheet.Cells(SelectedRow, LAST_SAVED_COLUMN)).Value

        DestinationSheet.Range( _
            DestinationSheet.Cells(SelectedRow, FIRST_DATA_COLUMN), _
            DestinationSheet.Cells(SelectedRow, LAST_SAVED_COLUMN)).Copy
        ArchiveSheet.Cells(ArchiveRow, FIRST_DATA_COLUMN).PasteSpecial xlPasteFormats
        Application.CutCopyMode = False

        ArchiveSheet.Cells(ArchiveRow, 39).Value = StatusValue
        ArchiveSheet.Cells(ArchiveRow, 40).Value = Reason
        ArchiveSheet.Cells(ArchiveRow, 41).Value = Now
        ArchiveSheet.Cells(ArchiveRow, 41).NumberFormat = "yyyy-mm-dd hh:mm:ss"
        ArchiveSheet.Cells(ArchiveRow, 42).Value = CurrentUserName()
        ArchiveSheet.Cells(ArchiveRow, 43).NumberFormat = "@"
        ArchiveSheet.Cells(ArchiveRow, 43).Value = _
            ReadCellText(DestinationSheet.Cells(SelectedRow, KEY_COLUMN))

        If StrComp(CStr(ArchiveSheet.Cells(ArchiveRow, 39).Value2), _
                StatusValue, vbTextCompare) <> 0 Then
            Err.Raise vbObjectError + 1201, "ArchiveDBWRow", _
                "The archive record could not be verified."
        End If
    End If

    'Show the exact archived DBW row immediately after Clear/Invalid is clicked.
    ArchiveSheet.Activate
    ArchiveSheet.Cells(ArchiveRow, FIRST_DATA_COLUMN).Select

End Sub

Private Sub UpdateSavedStatus( _
    ByVal RecordKey As String, _
    ByVal NewStatus As String)

    Dim SavedSheet As Worksheet
    Dim SavedRow As Long

    If Len(RecordKey) = 0 Then Exit Sub

    Set SavedSheet = EnsureSavedDataSheet()

    SavedRow = FindSavedRow(SavedSheet, RecordKey)

    If SavedRow = 0 Then Exit Sub

    SavedSheet.Cells(SavedRow, SAVE_STATUS).Value = NewStatus
    SavedSheet.Cells(SavedRow, SAVE_UPDATED_AT).Value = Now
    SavedSheet.Cells(SavedRow, SAVE_UPDATED_BY).Value = _
        CurrentUserName()

End Sub

'=========================================================
' DELETE VISIBLE DBW LINE ONLY
'=========================================================
Public Sub DeleteSelectedDBWLine()

    Dim DestinationSheet As Worksheet
    Dim SelectedRow As Long
    Dim UserChoice As VbMsgBoxResult

    Dim OriginalEvents As Boolean
    Dim OriginalScreenUpdating As Boolean

    On Error GoTo ErrorHandler

    Set DestinationSheet = RequiredWorksheet( _
                                ThisWorkbook, _
                                DBW_SHEET)

    If Not ActiveSheet Is DestinationSheet Then

        MsgBox _
            "Select a line on DBW first.", _
            vbExclamation, _
            "Select DBW Line"

        Exit Sub

    End If

    SelectedRow = ActiveCell.Row

    If SelectedRow < FIRST_DATA_ROW Or _
            SelectedRow > LAST_DATA_ROW Then

        MsgBox _
            "Select a populated DBW line.", _
            vbExclamation, _
            "Invalid Selection"

        Exit Sub

    End If

    If Len(ReadCellText(DestinationSheet.Cells( _
            SelectedRow, COL_INVOICE))) = 0 Then

        Exit Sub

    End If

    UserChoice = MsgBox( _
        "Delete this visible DBW line?" & _
        vbCrLf & vbCrLf & _
        "The saved record and Invoice Report will not be changed.", _
        vbQuestion + vbYesNo + vbDefaultButton2, _
        "Delete Visible Line")

    If UserChoice <> vbYes Then Exit Sub

    OriginalEvents = Application.EnableEvents
    OriginalScreenUpdating = Application.ScreenUpdating

    Application.EnableEvents = False
    Application.ScreenUpdating = False

    DestinationSheet.Range( _
        DestinationSheet.Cells( _
            SelectedRow, FIRST_DATA_COLUMN), _
        DestinationSheet.Cells( _
            SelectedRow, SOURCE_ROW_COLUMN)).Delete _
                Shift:=xlUp

SafeExit:

    Application.EnableEvents = OriginalEvents
    Application.ScreenUpdating = OriginalScreenUpdating

    RefreshAllDBWLineActions DestinationSheet
    Exit Sub

ErrorHandler:

    Application.EnableEvents = True
    Application.ScreenUpdating = True

    MsgBox _
        "The visible DBW line could not be deleted." & _
        vbCrLf & vbCrLf & _
        "Error " & Err.Number & ": " & Err.Description, _
        vbCritical, _
        "Delete Error"

End Sub

'=========================================================
' CREATE A PORTABLE SELF-CONTAINED DBW FILE
'=========================================================
Public Sub GenerateSeparateDBWFile()

    Dim SourceSheet As Worksheet
    Dim SavePath As Variant
    Dim SuggestedName As String
    Dim ActivitySequence As String
    Dim InvoiceReference As String
    Dim OriginalEvents As Boolean
    Dim OriginalScreenUpdating As Boolean
    Dim OriginalAlerts As Boolean
    Dim SettingsCaptured As Boolean
    Dim ErrorNumber As Long
    Dim ErrorDescription As String

    On Error GoTo ErrorHandler

    Set SourceSheet = RequiredWorksheet( _
        ThisWorkbook, _
        DBW_SHEET)

    ActivitySequence = ReadCellText(SourceSheet.Range("B2"))
    InvoiceReference = ReadCellText(SourceSheet.Range("B3"))

    If Len(ActivitySequence) > 0 Then
        SuggestedName = _
            "DBW Activity " & _
            SafeFileName(ActivitySequence) & _
            ".xlsm"
    ElseIf Len(InvoiceReference) > 0 Then
        SuggestedName = _
            "DBW " & _
            SafeFileName(InvoiceReference) & _
            ".xlsm"
    Else
        SuggestedName = "DBW Portable Copy.xlsm"
    End If

    SavePath = Application.GetSaveAsFilename( _
        InitialFileName:=SuggestedName, _
        FileFilter:= _
            "Excel Macro-Enabled Workbook (*.xlsm), *.xlsm", _
        Title:= _
            "Save a Self-Contained DBW File")

    If VarType(SavePath) = vbBoolean Then
        If SavePath = False Then Exit Sub
    End If

    If LCase$(Right$(CStr(SavePath), 5)) <> ".xlsm" Then
        SavePath = CStr(SavePath) & ".xlsm"
    End If

    If StrComp( _
            CStr(SavePath), _
            ThisWorkbook.FullName, _
            vbTextCompare) = 0 Then
        Err.Raise _
            vbObjectError + 1600, _
            "GenerateSeparateDBWFile", _
            "Choose a new filename. The portable copy cannot overwrite the open workbook."
    End If

    OriginalEvents = Application.EnableEvents
    OriginalScreenUpdating = Application.ScreenUpdating
    OriginalAlerts = Application.DisplayAlerts
    SettingsCaptured = True

    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    'Save the latest dashboard and line history into this workbook first.
    SaveDBWHistorySilent SourceSheet
    ThisWorkbook.Save

    'SaveCopyAs preserves VBA, hidden history sheets, source reports, and buttons.
    ThisWorkbook.SaveCopyAs CStr(SavePath)

SafeExit:

    On Error Resume Next

    If SettingsCaptured Then
        Application.EnableEvents = OriginalEvents
        Application.ScreenUpdating = OriginalScreenUpdating
        Application.DisplayAlerts = OriginalAlerts
    Else
        Application.EnableEvents = True
        Application.ScreenUpdating = True
        Application.DisplayAlerts = True
    End If

    On Error GoTo 0

    If ErrorNumber = 0 Then
        MsgBox _
            "A self-contained DBW file was created:" & _
            vbCrLf & vbCrLf & _
            CStr(SavePath) & _
            vbCrLf & vbCrLf & _
            "The copy includes its VBA and saved history. " & _
            "It does not require OneDrive.", _
            vbInformation, _
            "Portable DBW File Created"
    End If

    Exit Sub

ErrorHandler:

    ErrorNumber = Err.Number
    ErrorDescription = Err.Description

    On Error Resume Next

    If SettingsCaptured Then
        Application.EnableEvents = OriginalEvents
        Application.ScreenUpdating = OriginalScreenUpdating
        Application.DisplayAlerts = OriginalAlerts
    Else
        Application.EnableEvents = True
        Application.ScreenUpdating = True
        Application.DisplayAlerts = True
    End If

    On Error GoTo 0

    MsgBox _
        "The portable DBW file could not be created." & _
        vbCrLf & vbCrLf & _
        "Error " & ErrorNumber & ": " & ErrorDescription, _
        vbCritical, _
        "Portable File Error"

End Sub

Private Sub SaveDBWHistorySilent( _
    ByVal DBWSheet As Worksheet)

    Dim HistorySheet As Worksheet
    Dim InvoiceReference As String
    Dim HistoryRow As Long
    Dim CurrentRow As Long
    Dim LastPopulatedRow As Long

    If DBWSheet Is Nothing Then Exit Sub

    InvoiceReference = ReadCellText(DBWSheet.Range("B3"))

    If Len(InvoiceReference) = 0 Then
        Err.Raise _
            vbObjectError + 1601, _
            "SaveDBWHistorySilent", _
            "Enter an Invoice Reference in B3 before creating a portable copy."
    End If

    Set HistorySheet = EnsureDBWHistorySheet()
    HistoryRow = FindDBWHistoryRow( _
        HistorySheet, _
        InvoiceReference)

    If HistoryRow = 0 Then
        HistoryRow = NextUsedRow(HistorySheet)
    End If

    With HistorySheet
        .Cells(HistoryRow, 1).NumberFormat = "@"
        .Cells(HistoryRow, 1).Value = InvoiceReference
        .Cells(HistoryRow, 2).NumberFormat = "@"
        .Cells(HistoryRow, 2).Value = DBWSheet.Range("B2").Value
        .Cells(HistoryRow, 3).NumberFormat = "@"
        .Cells(HistoryRow, 3).Value = DBWSheet.Range("B4").Value
        .Cells(HistoryRow, 4).Value = DBWSheet.Range("E2").Value
        .Cells(HistoryRow, 4).NumberFormat = "#,##0.00"
        .Cells(HistoryRow, 5).Value = DBWSheet.Range("E3").Value
        .Cells(HistoryRow, 6).Value = Now
        .Cells(HistoryRow, 6).NumberFormat = _
            "yyyy-mm-dd hh:mm:ss"
        .Cells(HistoryRow, 7).Value = CurrentUserName()
    End With

    LastPopulatedRow = DBWSheet.Cells( _
        DBWSheet.Rows.Count, _
        COL_INVOICE).End(xlUp).Row

    If LastPopulatedRow > LAST_DATA_ROW Then
        LastPopulatedRow = LAST_DATA_ROW
    End If

    If LastPopulatedRow >= FIRST_DATA_ROW Then
        For CurrentRow = FIRST_DATA_ROW To LastPopulatedRow
            If Len(ReadCellText(DBWSheet.Cells( _
                    CurrentRow, COL_INVOICE))) > 0 Then
                RefreshPPGPromoFamilyForRow DBWSheet, CurrentRow
                SaveDBWRow DBWSheet, CurrentRow
            End If
        Next CurrentRow
    End If

End Sub

'=========================================================
' CLIENT AND CUSTOMER SIGN ON USING ACTIVITY SEQUENCE
' Optimized: one source lookup per Activity Seq#
'=========================================================
Public Sub EnsureDBWLookupFormulas( _
    ByVal DestinationSheet As Worksheet, _
    ByVal DestinationRow As Long)

    Dim ClientSignOn As String
    Dim CustomerSignOn As String

    If DestinationSheet Is Nothing Then Exit Sub

    If DestinationRow < FIRST_DATA_ROW Or _
            DestinationRow > LAST_DATA_ROW Then
        Exit Sub
    End If

    If GetActivitySignOnValues( _
            DestinationSheet, _
            ClientSignOn, _
            CustomerSignOn) Then

        WriteText _
            DestinationSheet.Cells( _
                DestinationRow, COL_CLIENT), _
            ClientSignOn

        WriteText _
            DestinationSheet.Cells( _
                DestinationRow, COL_CUSTOMER), _
            CustomerSignOn

    Else

        DestinationSheet.Cells( _
            DestinationRow, COL_CLIENT).ClearContents
        DestinationSheet.Cells( _
            DestinationRow, COL_CUSTOMER).ClearContents

    End If


    PopulatePPGPromoFamily DestinationSheet, DestinationRow

End Sub

'=========================================================
' PPG / PROMO FAMILY LOOKUP
' Priority: Case UPC, Item Code, Item UPC
'=========================================================
Public Sub RefreshPPGPromoFamilyForRow( _
    ByVal DestinationSheet As Worksheet, _
    ByVal DestinationRow As Long)

    If DestinationSheet Is Nothing Then Exit Sub
    If DestinationRow < FIRST_DATA_ROW Or _
            DestinationRow > LAST_DATA_ROW Then Exit Sub

    PopulatePPGPromoFamily DestinationSheet, DestinationRow

End Sub

Private Sub PopulatePPGPromoFamily( _
    ByVal DestinationSheet As Worksheet, _
    ByVal DestinationRow As Long)

    Dim LookupSheet As Worksheet
    Dim PromoFamilyResult As String
    Dim DBWGroupResult As String
    Dim LookupKey As String

    If DestinationSheet Is Nothing Then Exit Sub

    Set LookupSheet = RequiredWorksheet( _
        DestinationSheet.Parent, _
        PPG_SHEET)

    '1) Case UPC: 10-digit first, then 5-digit.
    LookupKey = NormalizeLookupText(DestinationSheet.Cells(DestinationRow, COL_CASE_UPC_10).Value2)
    If IsValidUPC(LookupKey) Then
        If TryGetPPGValue(LookupSheet, PPG_COL_CASE_UPC, LookupKey, PromoFamilyResult, DBWGroupResult) Then
            WriteText DestinationSheet.Cells(DestinationRow, COL_PPG_PROMO_FAMILY), PromoFamilyResult
            WriteText DestinationSheet.Cells(DestinationRow, COL_DBW_GROUP), DBWGroupResult
            Exit Sub
        End If
    End If

    LookupKey = NormalizeLookupText(DestinationSheet.Cells(DestinationRow, COL_CASE_UPC_5).Value2)
    If IsValidUPC(LookupKey) Then
        If TryGetPPGValue(LookupSheet, PPG_COL_CASE_UPC, LookupKey, PromoFamilyResult, DBWGroupResult) Then
            WriteText DestinationSheet.Cells(DestinationRow, COL_PPG_PROMO_FAMILY), PromoFamilyResult
            WriteText DestinationSheet.Cells(DestinationRow, COL_DBW_GROUP), DBWGroupResult
            Exit Sub
        End If
    End If

    '2) Item Code.
    LookupKey = NormalizeLookupText(DestinationSheet.Cells(DestinationRow, COL_ITEM_CODE).Value2)
    If Len(LookupKey) > 0 Then
        If TryGetPPGValue(LookupSheet, PPG_COL_ITEM_CODE, LookupKey, PromoFamilyResult, DBWGroupResult) Then
            WriteText DestinationSheet.Cells(DestinationRow, COL_PPG_PROMO_FAMILY), PromoFamilyResult
            WriteText DestinationSheet.Cells(DestinationRow, COL_DBW_GROUP), DBWGroupResult
            Exit Sub
        End If
    End If

    '3) Item UPC: 10-digit first, then 5-digit.
    LookupKey = NormalizeLookupText(DestinationSheet.Cells(DestinationRow, COL_ITEM_UPC_10).Value2)
    If IsValidUPC(LookupKey) Then
        If TryGetPPGValue(LookupSheet, PPG_COL_ITEM_UPC, LookupKey, PromoFamilyResult, DBWGroupResult) Then
            WriteText DestinationSheet.Cells(DestinationRow, COL_PPG_PROMO_FAMILY), PromoFamilyResult
            WriteText DestinationSheet.Cells(DestinationRow, COL_DBW_GROUP), DBWGroupResult
            Exit Sub
        End If
    End If

    LookupKey = NormalizeLookupText(DestinationSheet.Cells(DestinationRow, COL_ITEM_UPC_5).Value2)
    If IsValidUPC(LookupKey) Then
        If TryGetPPGValue(LookupSheet, PPG_COL_ITEM_UPC, LookupKey, PromoFamilyResult, DBWGroupResult) Then
            WriteText DestinationSheet.Cells(DestinationRow, COL_PPG_PROMO_FAMILY), PromoFamilyResult
            WriteText DestinationSheet.Cells(DestinationRow, COL_DBW_GROUP), DBWGroupResult
            Exit Sub
        End If
    End If

    '4) No match. Change this constant to vbNullString for blank output.
    WriteText DestinationSheet.Cells(DestinationRow, COL_PPG_PROMO_FAMILY), PPG_NO_MATCH_VALUE
    WriteText DestinationSheet.Cells(DestinationRow, COL_DBW_GROUP), PPG_NO_MATCH_VALUE
End Sub

Private Function TryGetPPGValue( _
    ByVal LookupSheet As Worksheet, _
    ByVal LookupColumn As Long, _
    ByVal LookupKey As String, _
    ByRef PromoFamilyResult As String, _
    ByRef DBWGroupResult As String) As Boolean

    Dim LastLookupRow As Long
    Dim LookupValues As Variant
    Dim PromoFamilyValues As Variant
    Dim DBWGroupValues As Variant
    Dim RowIndex As Long
    Dim CandidateKey As String

    PromoFamilyResult = vbNullString
    DBWGroupResult = vbNullString
    If LookupSheet Is Nothing Then Exit Function
    If Len(LookupKey) = 0 Then Exit Function

    LastLookupRow = LookupSheet.Cells(LookupSheet.Rows.Count, LookupColumn).End(xlUp).Row
    If LastLookupRow < PPG_FIRST_DATA_ROW Then Exit Function

    LookupValues = LookupSheet.Range(LookupSheet.Cells(PPG_FIRST_DATA_ROW, LookupColumn), _
        LookupSheet.Cells(LastLookupRow, LookupColumn)).Value2
    PromoFamilyValues = LookupSheet.Range(LookupSheet.Cells(PPG_FIRST_DATA_ROW, PPG_COL_PROMO_FAMILY), _
        LookupSheet.Cells(LastLookupRow, PPG_COL_PROMO_FAMILY)).Value2
    DBWGroupValues = LookupSheet.Range(LookupSheet.Cells(PPG_FIRST_DATA_ROW, PPG_COL_DBW_GROUP), _
        LookupSheet.Cells(LastLookupRow, PPG_COL_DBW_GROUP)).Value2

    If LastLookupRow = PPG_FIRST_DATA_ROW Then
        CandidateKey = NormalizeLookupText(LookupValues)
        If StrComp(CandidateKey, LookupKey, vbTextCompare) = 0 Then
            PromoFamilyResult = SafeVariantText(PromoFamilyValues)
            DBWGroupResult = SafeVariantText(DBWGroupValues)
            TryGetPPGValue = True
        End If
        Exit Function
    End If

    For RowIndex = 1 To UBound(LookupValues, 1)
        CandidateKey = NormalizeLookupText(LookupValues(RowIndex, 1))
        If StrComp(CandidateKey, LookupKey, vbTextCompare) = 0 Then
            PromoFamilyResult = SafeVariantText(PromoFamilyValues(RowIndex, 1))
            DBWGroupResult = SafeVariantText(DBWGroupValues(RowIndex, 1))
            TryGetPPGValue = True
            Exit Function
        End If
    Next RowIndex
End Function

Private Function IsValidUPC(ByVal UPCValue As String) As Boolean
    Dim CharacterIndex As Long
    Dim CurrentCharacter As String
    If Len(UPCValue) <> 10 And Len(UPCValue) <> 5 Then Exit Function
    For CharacterIndex = 1 To Len(UPCValue)
        CurrentCharacter = Mid$(UPCValue, CharacterIndex, 1)
        If CurrentCharacter < "0" Or CurrentCharacter > "9" Then Exit Function
    Next CharacterIndex
    IsValidUPC = True
End Function

Private Function NormalizeLookupText(ByVal SourceValue As Variant) As String
    If IsError(SourceValue) Or IsEmpty(SourceValue) Then Exit Function
    If IsNumeric(SourceValue) Then
        NormalizeLookupText = Format$(SourceValue, "0")
    Else
        NormalizeLookupText = Trim$(CStr(SourceValue))
    End If
End Function


Private Function GetActivitySignOnValues( _
    ByVal DestinationSheet As Worksheet, _
    ByRef ClientSignOn As String, _
    ByRef CustomerSignOn As String) As Boolean

    Static CachedActivity As String
    Static CachedClientSignOn As String
    Static CachedCustomerSignOn As String
    Static CachedFound As Boolean

    Dim LookupSheet As Worksheet
    Dim ActivitySequence As String
    Dim NormalizedActivity As String
    Dim ActivityColumn As Long
    Dim ClientSignOnColumn As Long
    Dim CustomerSignOnColumn As Long
    Dim LastLookupRow As Long
    Dim SourceData As Variant
    Dim SourceIndex As Long

    If DestinationSheet Is Nothing Then Exit Function

    ActivitySequence = ReadCellText( _
        DestinationSheet.Range("B2"))

    NormalizedActivity = NormalizeKeyPart(ActivitySequence)

    If Len(NormalizedActivity) = 0 Then
        CachedActivity = vbNullString
        CachedClientSignOn = vbNullString
        CachedCustomerSignOn = vbNullString
        CachedFound = False
        Exit Function
    End If

    If StrComp( _
            CachedActivity, _
            NormalizedActivity, _
            vbBinaryCompare) = 0 Then

        ClientSignOn = CachedClientSignOn
        CustomerSignOn = CachedCustomerSignOn
        GetActivitySignOnValues = CachedFound
        Exit Function

    End If

    CachedActivity = NormalizedActivity
    CachedClientSignOn = vbNullString
    CachedCustomerSignOn = vbNullString
    CachedFound = False

    Set LookupSheet = RequiredWorksheet( _
        DestinationSheet.Parent, _
        LOOKUP_SHEET)

    ActivityColumn = FindColumn( _
        LookupSheet, 1, _
        Array("Activityseq", "Activity Seq", "Activity Sequence"))

    ClientSignOnColumn = FindColumn( _
        LookupSheet, 1, _
        Array("CustomerCode", "Customer Code"))

    CustomerSignOnColumn = FindColumn( _
        LookupSheet, 1, _
        Array("ClientCustomerCode", "Client Customer Code"))

    RequireColumn ActivityColumn, "Activityseq"
    RequireColumn ClientSignOnColumn, "CustomerCode"
    RequireColumn CustomerSignOnColumn, "ClientCustomerCode"

    LastLookupRow = LookupSheet.Cells( _
        LookupSheet.Rows.Count, _
        ActivityColumn).End(xlUp).Row

    If LastLookupRow < 2 Then Exit Function

    SourceData = LookupSheet.Range( _
        LookupSheet.Cells(2, 1), _
        LookupSheet.Cells( _
            LastLookupRow, _
            Application.Max( _
                ActivityColumn, _
                ClientSignOnColumn, _
                CustomerSignOnColumn))).Value2

    For SourceIndex = 1 To UBound(SourceData, 1)

        If StrComp( _
                NormalizeKeyPart(CStr(SourceData( _
                    SourceIndex, ActivityColumn))), _
                NormalizedActivity, _
                vbTextCompare) = 0 Then

            CachedClientSignOn = SafeVariantText( _
                SourceData(SourceIndex, ClientSignOnColumn))

            CachedCustomerSignOn = SafeVariantText( _
                SourceData(SourceIndex, CustomerSignOnColumn))

            CachedFound = True
            Exit For

        End If

    Next SourceIndex

    ClientSignOn = CachedClientSignOn
    CustomerSignOn = CachedCustomerSignOn
    GetActivitySignOnValues = CachedFound

End Function

Private Function SafeVariantText( _
    ByVal SourceValue As Variant) As String

    If IsError(SourceValue) Or IsEmpty(SourceValue) Then
        SafeVariantText = vbNullString
    Else
        SafeVariantText = Trim$(CStr(SourceValue))
    End If

End Function

Public Sub RefreshDBWSignOnValues( _
    ByVal DestinationSheet As Worksheet)

    Dim LastPopulatedRow As Long
    Dim RowCount As Long
    Dim ClientSignOn As String
    Dim CustomerSignOn As String
    Dim ClientValues() As Variant
    Dim CustomerValues() As Variant
    Dim RowIndex As Long

    If DestinationSheet Is Nothing Then Exit Sub

    LastPopulatedRow = DestinationSheet.Cells( _
        DestinationSheet.Rows.Count, _
        COL_INVOICE).End(xlUp).Row

    If LastPopulatedRow < FIRST_DATA_ROW Then Exit Sub
    If LastPopulatedRow > LAST_DATA_ROW Then _
        LastPopulatedRow = LAST_DATA_ROW

    RowCount = LastPopulatedRow - FIRST_DATA_ROW + 1

    ReDim ClientValues(1 To RowCount, 1 To 1)
    ReDim CustomerValues(1 To RowCount, 1 To 1)

    If GetActivitySignOnValues( _
            DestinationSheet, _
            ClientSignOn, _
            CustomerSignOn) Then

        For RowIndex = 1 To RowCount
            ClientValues(RowIndex, 1) = ClientSignOn
            CustomerValues(RowIndex, 1) = CustomerSignOn
        Next RowIndex

    End If

    DestinationSheet.Cells( _
        FIRST_DATA_ROW, COL_CLIENT).Resize( _
            RowCount, 1).NumberFormat = "@"

    DestinationSheet.Cells( _
        FIRST_DATA_ROW, COL_CUSTOMER).Resize( _
            RowCount, 1).NumberFormat = "@"

    DestinationSheet.Cells( _
        FIRST_DATA_ROW, COL_CLIENT).Resize( _
            RowCount, 1).Value = ClientValues

    DestinationSheet.Cells( _
        FIRST_DATA_ROW, COL_CUSTOMER).Resize( _
            RowCount, 1).Value = CustomerValues

End Sub

'=========================================================
' CLEAR DBW OUTPUT
'=========================================================
Public Sub ClearInvoiceOutput( _
    ByVal DestinationSheet As Worksheet)

    If DestinationSheet Is Nothing Then Exit Sub

    DestinationSheet.Range( _
        DestinationSheet.Cells( _
            FIRST_DATA_ROW, FIRST_DATA_COLUMN), _
        DestinationSheet.Cells( _
            LAST_DATA_ROW, SOURCE_ROW_COLUMN) _
        ).ClearContents

    With DestinationSheet.Range( _
            DestinationSheet.Cells( _
                FIRST_DATA_ROW, CLEAR_COLUMN), _
            DestinationSheet.Cells( _
                LAST_DATA_ROW, INVALID_COLUMN))

        .Interior.Pattern = xlNone
        .Font.Bold = False
        .Font.ColorIndex = xlAutomatic

    End With

    DestinationSheet.Columns(KEY_COLUMN).Hidden = True
    DestinationSheet.Columns(SOURCE_ROW_COLUMN).Hidden = True

End Sub

'=========================================================
' SOURCE HEADER HELPERS
'=========================================================
Private Function FindHeaderRow( _
    ByVal SourceWorksheet As Worksheet) As Long

    Dim RowNumber As Long

    For RowNumber = 1 To MAX_HEADER_ROW

        If FindColumn( _
                SourceWorksheet, _
                RowNumber, _
                Array( _
                    "Invoice Reference", _
                    "Invoice Number", _
                    "Invoice #")) > 0 Then

            FindHeaderRow = RowNumber
            Exit Function

        End If

    Next RowNumber

End Function

Private Function FindColumn( _
    ByVal SourceWorksheet As Worksheet, _
    ByVal HeaderRow As Long, _
    ByVal HeaderAliases As Variant) As Long

    Dim CurrentColumn As Long
    Dim FinalColumn As Long
    Dim CurrentHeader As String
    Dim HeaderAlias As Variant

    FinalColumn = LastUsedColumn(SourceWorksheet, HeaderRow)

    For CurrentColumn = 1 To FinalColumn

        CurrentHeader = NormalizeHeader( _
            HeaderCellText(SourceWorksheet.Cells( _
                HeaderRow, CurrentColumn)))

        For Each HeaderAlias In HeaderAliases

            If StrComp( _
                    CurrentHeader, _
                    NormalizeHeader(CStr(HeaderAlias)), _
                    vbTextCompare) = 0 Then

                FindColumn = CurrentColumn
                Exit Function

            End If

        Next HeaderAlias

    Next CurrentColumn

End Function

Private Sub RequireColumn( _
    ByVal ColumnNumber As Long, _
    ByVal HeaderName As String)

    If ColumnNumber <= 0 Then

        Err.Raise _
            vbObjectError + 1300, _
            "RequireColumn", _
            "Required header not found: " & HeaderName

    End If

End Sub

Private Function HeaderCellText( _
    ByVal HeaderCell As Range) As String

    Dim HeaderValue As Variant

    If HeaderCell.MergeCells Then

        HeaderValue = _
            HeaderCell.MergeArea.Cells(1, 1).Value2

    Else

        HeaderValue = HeaderCell.Value2

    End If

    If IsError(HeaderValue) Or IsEmpty(HeaderValue) Then

        HeaderCellText = vbNullString

    Else

        HeaderCellText = CStr(HeaderValue)

    End If

End Function

Private Function LastUsedColumn( _
    ByVal TargetSheet As Worksheet, _
    ByVal TargetRow As Long) As Long

    Dim LastCell As Range

    Set LastCell = TargetSheet.Rows(TargetRow).Find( _
                        What:="*", _
                        After:=TargetSheet.Cells(TargetRow, 1), _
                        LookIn:=xlValues, _
                        LookAt:=xlPart, _
                        SearchOrder:=xlByColumns, _
                        SearchDirection:=xlPrevious, _
                        MatchCase:=False)

    If LastCell Is Nothing Then
        LastUsedColumn = 1
    Else
        LastUsedColumn = LastCell.Column
    End If

End Function

'=========================================================
' WORKSHEET HELPERS
'=========================================================
Private Function RequiredWorksheet( _
    ByVal ParentWorkbook As Workbook, _
    ByVal WorksheetName As String) As Worksheet

    Set RequiredWorksheet = _
        FindWorksheet(ParentWorkbook, WorksheetName)

    If RequiredWorksheet Is Nothing Then

        Err.Raise _
            vbObjectError + 1301, _
            "RequiredWorksheet", _
            "Worksheet not found: " & WorksheetName

    End If

End Function

Private Function FindWorksheet( _
    ByVal ParentWorkbook As Workbook, _
    ByVal WorksheetName As String) As Worksheet

    If ParentWorkbook Is Nothing Then Exit Function

    On Error Resume Next

    Set FindWorksheet = _
        ParentWorkbook.Worksheets(WorksheetName)

    On Error GoTo 0

End Function

'=========================================================
' GENERAL VALUE HELPERS
'=========================================================
Private Sub CopyValue( _
    ByVal SourceCell As Range, _
    ByVal DestinationCell As Range)

    If IsError(SourceCell.Value) Or _
            IsEmpty(SourceCell.Value) Then

        DestinationCell.ClearContents

    Else

        DestinationCell.Value = SourceCell.Value

    End If

End Sub

Private Sub CopyDate( _
    ByVal SourceCell As Range, _
    ByVal DestinationCell As Range)

    CopyValue SourceCell, DestinationCell

    If IsDate(DestinationCell.Value) Then
        DestinationCell.NumberFormat = "yyyy-mm-dd"
    End If

End Sub

Private Sub WriteText( _
    ByVal DestinationCell As Range, _
    ByVal TextValue As String)

    If Len(TextValue) = 0 Then

        DestinationCell.ClearContents

    Else

        DestinationCell.NumberFormat = "@"
        DestinationCell.Value = TextValue

    End If

End Sub

Private Function ReadCellText( _
    ByVal SourceCell As Range) As String

    Dim CellValue As Variant
    Dim DisplayValue As String

    If SourceCell Is Nothing Then Exit Function

    On Error Resume Next
    CellValue = SourceCell.Value2
    On Error GoTo 0

    If IsError(CellValue) Or IsEmpty(CellValue) Or IsNull(CellValue) Then
        Exit Function
    End If

    On Error Resume Next
    DisplayValue = Trim$(SourceCell.Text)
    On Error GoTo 0

    If Len(DisplayValue) = 0 Or _
            InStr(1, DisplayValue, "#") > 0 Or _
            InStr(1, DisplayValue, "E+", _
                  vbTextCompare) > 0 Then

        If IsNumeric(CellValue) Then

            DisplayValue = Format$(CellValue, "0")

        Else

            DisplayValue = Trim$(CStr(CellValue))

        End If

    End If

    ReadCellText = DisplayValue

End Function

Private Function ExtractDigits( _
    ByVal SourceCell As Range) As String

    Dim SourceText As String
    Dim CharacterNumber As Long
    Dim CurrentCharacter As String
    Dim Result As String

    SourceText = ReadCellText(SourceCell)

    For CharacterNumber = 1 To Len(SourceText)

        CurrentCharacter = Mid$( _
                            SourceText, _
                            CharacterNumber, _
                            1)

        If CurrentCharacter >= "0" And _
                CurrentCharacter <= "9" Then

            Result = Result & CurrentCharacter

        End If

    Next CharacterNumber

    ExtractDigits = Result

End Function

Private Function InvoiceMatches( _
    ByVal FirstValue As String, _
    ByVal SecondValue As String) As Boolean

    InvoiceMatches = _
        (StrComp( _
            NormalizeKeyPart(FirstValue), _
            NormalizeKeyPart(SecondValue), _
            vbTextCompare) = 0)

End Function

Private Function NormalizeKeyPart( _
    ByVal TextValue As String) As String

    Dim Result As String

    Result = UCase$(Trim$(TextValue))

    Result = Replace(Result, Chr$(160), vbNullString)
    Result = Replace(Result, vbCr, vbNullString)
    Result = Replace(Result, vbLf, vbNullString)
    Result = Replace(Result, vbTab, vbNullString)
    Result = Replace(Result, " ", vbNullString)
    Result = Replace(Result, "|", vbNullString)

    NormalizeKeyPart = Result

End Function

Private Function NormalizeHeader( _
    ByVal HeaderText As String) As String

    Dim Result As String

    Result = LCase$(Trim$(HeaderText))

    Result = Replace(Result, Chr$(160), vbNullString)
    Result = Replace(Result, vbCr, vbNullString)
    Result = Replace(Result, vbLf, vbNullString)
    Result = Replace(Result, vbTab, vbNullString)
    Result = Replace(Result, " ", vbNullString)
    Result = Replace(Result, "-", vbNullString)
    Result = Replace(Result, "_", vbNullString)
    Result = Replace(Result, "/", vbNullString)
    Result = Replace(Result, ".", vbNullString)
    Result = Replace(Result, ":", vbNullString)
    Result = Replace(Result, "#", vbNullString)
    Result = Replace(Result, "(", vbNullString)
    Result = Replace(Result, ")", vbNullString)

    NormalizeHeader = Result

End Function

Private Function NextUsedRow( _
    ByVal TargetSheet As Worksheet) As Long

    Dim LastCell As Range

    Set LastCell = TargetSheet.Cells.Find( _
                        What:="*", _
                        After:=TargetSheet.Cells(1, 1), _
                        LookIn:=xlFormulas, _
                        LookAt:=xlPart, _
                        SearchOrder:=xlByRows, _
                        SearchDirection:=xlPrevious, _
                        MatchCase:=False)

    If LastCell Is Nothing Then

        NextUsedRow = 2

    ElseIf LastCell.Row < 2 Then

        NextUsedRow = 2

    Else

        NextUsedRow = LastCell.Row + 1

    End If

End Function

Private Function CurrentUserName() As String

    CurrentUserName = Trim$(Environ$("Username"))

    If Len(CurrentUserName) = 0 Then
        CurrentUserName = Application.UserName
    End If

End Function

Private Function ColumnLetter( _
    ByVal ColumnNumber As Long) As String

    ColumnLetter = Split( _
        ThisWorkbook.Worksheets(1).Cells( _
            1, ColumnNumber).Address(False, False), _
        "1")(0)

End Function

Private Function SafeFileName( _
    ByVal FileNameText As String) As String

    Dim InvalidCharacters As Variant
    Dim CharacterValue As Variant
    Dim Result As String

    Result = Trim$(FileNameText)

    InvalidCharacters = Array( _
        "\", "/", ":", "*", "?", _
        """", "<", ">", "|")

    For Each CharacterValue In InvalidCharacters

        Result = Replace( _
                    Result, _
                    CStr(CharacterValue), _
                    "_")

    Next CharacterValue

    If Len(Result) = 0 Then
        Result = "DBW Export"
    End If

    SafeFileName = Result

End Function

'=========================================================
' EMERGENCY RESET
'=========================================================
'=========================================================
' FORCE FULL DASHBOARD REBUILD (run this via Alt+F8)
'=========================================================
Public Sub RebuildDBWDashboard()
    SetupDBWToolDashboard True
End Sub


Public Sub ResetExcelApplicationSettings()

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.StatusBar = False

    MsgBox _
        "Excel settings were restored.", _
        vbInformation, _
        "Excel Settings Restored"

End Sub


