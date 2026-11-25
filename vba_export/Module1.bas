Attribute VB_Name = "Module1"
Option Explicit

'=========================================================
' PASTE THIS INTO A STANDARD MODULE (Insert > Module)
' Replaces the existing DBW standard module.
'=========================================================

'=========================================================
' WORKSHEET NAMES
'=========================================================
Private Const SOURCE_SHEET As String = "Invoice Report"
Private Const LOOKUP_SHEET As String = "Dispute Summary Report"
Private Const DBW_SHEET As String = "DBW"
Private Const PPG_SHEET As String = "PPG"

Private Const SAVED_SHEET As String = "DBW Saved Data"
Private Const READY_TO_CLEAR_SHEET As String = "Cleared"
Private Const INVALID_SHEET As String = "Invalid Line Items"
Private Const NON_TRADE_SHEET As String = "Non Trade"
Private Const HISTORY_SHEET As String = "DBW History"
Private Const HISTORY_COLUMN_COUNT As Long = 46          'AT: width of the DBW History sheet in the save file
Private Const HIST_COL_ACTIVITY As Long = 1              'A  ACTIVITY SEQ#
Private Const HIST_COL_AMOUNT As Long = 2                'B  DEDUCTION AMOUNT
Private Const HIST_COL_INVOICE As Long = 3               'C  INVOICE REFERENCE
Private Const HIST_COL_LINE As Long = 4                  'D  Line #
Private Const HIST_COL_ITEM_CODE As Long = 8             'H  Item Code
Private Const HIST_COL_DESCRIPTION As Long = 13          'M  Product Description
Private Const HIST_COL_CLIENT_REF As Long = 43           'AQ Client Reference
Private Const HIST_COL_PROMO_TYPE As Long = 44           'AR Promotion Type

'=========================================================
' DBW SETTINGS
'=========================================================
Private Const FIRST_DATA_ROW As Long = 8
Private Const LAST_DATA_ROW As Long = 1000

Private Const TABLE_HEADER_ROW As Long = 7
Private Const FIRST_DATA_COLUMN As Long = 1         'A
Private Const LAST_SAVED_COLUMN As Long = 28        'AB

Private Const DISPOSITION_COLUMN As Long = 29       'AC "Status" dropdown (Ready to Clear Bot / Invalid / Non-Trade only)
Private Const KEY_COLUMN As Long = 30               'AD
Private Const SOURCE_ROW_COLUMN As Long = 31        'AE

Private Const DISPOSITION_CLEAR As String = "Ready to Clear Bot"
Private Const DISPOSITION_INVALID As String = "Invalid"
Private Const DISPOSITION_NON_TRADE As String = "Non-Trade"
Private Const DISPOSITION_LIST As String = "Ready to Clear Bot,Invalid,Non-Trade"

'=========================================================
' DBW FIELD COLUMNS
'=========================================================
Private Const COL_CLIENT As Long = 1                'A
Private Const COL_CUSTOMER As Long = 2              'B
Private Const COL_INVOICE As Long = 3               'C

Private Const COL_ITEM_CODE As Long = 4             'D
Private Const COL_CASE_UPC_10 As Long = 5           'E
Private Const COL_CASE_UPC_5 As Long = 6            'F
Private Const COL_ITEM_UPC_10 As Long = 7           'G
Private Const COL_ITEM_UPC_5 As Long = 8            'H

Private Const COL_DESCRIPTION As Long = 9           'I
Private Const COL_PPG_PROMO_FAMILY As Long = 14     'N
Private Const COL_DBW_GROUP As Long = 15            'O
Private Const COL_PACK As Long = 10                 'J
Private Const COL_SIZE As Long = 11                 'K

Private Const COL_RATE As Long = 17                 'Q
Private Const COL_QUANTITY As Long = 18             'R
Private Const COL_TOTAL As Long = 20                'T

Private Const COL_ALLOWANCE As Long = 21            'U
Private Const COL_CONTRACT As Long = 23             'W
Private Const COL_CONTRACT_START_DATE As Long = 24  'X
Private Const COL_CONTRACT_END_DATE As Long = 25    'Y

Private Const COL_ACOSTA_EVENT As Long = 26         'Z
Private Const COL_PROMO_ID As Long = 27             'AA
Private Const SOURCE_COL_QUANTITY As Long = 28        'AB
Private Const SOURCE_COL_UNIT_RATE As Long = 29       'AC
Private Const SOURCE_COL_TOTAL As Long = 30           'AD
Private Const SOURCE_COL_PACK As Long = 33            'AG
Private Const SOURCE_COL_SIZE As Long = 34            'AH
Private Const SOURCE_COL_ALLOWANCE_TYPE As Long = 38  'AL

'=========================================================
' PPG LOOKUP COLUMNS
'=========================================================
Private Const PPG_COL_ITEM_CODE As Long = 8          'H (MFR Item Code)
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
Private Const SAVE_DISPOSITION_COLUMN As Long = 33   'saved column 33 holds the Clear / Invalid / Non-Trade selection
Private Const SAVE_TOTAL_COLUMNS As Long = 33

'=========================================================
' ARCHIVE SHEET COLUMNS (Invalid Line Items / Non Trade)
' The DBW row is copied to A:AB; the disposition columns follow it.
'=========================================================
Private Const ARCHIVE_STATUS_COLUMN As Long = 28
Private Const ARCHIVE_REASON_COLUMN As Long = 29
Private Const ARCHIVE_PROCESSED_AT_COLUMN As Long = 30
Private Const ARCHIVE_PROCESSED_BY_COLUMN As Long = 31
Private Const ARCHIVE_KEY_COLUMN As Long = 32

Private Const MAX_HEADER_ROW As Long = 100


'=========================================================
' SET UP ACOSTA DBW TOOL DASHBOARD
'=========================================================
Public Sub SetupDBWToolDashboard( _
    Optional ByVal ShowCompletionMessage As Boolean = True)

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

        '--- Remove the legacy Line # column A if still present ---
        Dim HeaderCheck As String
        On Error Resume Next
        HeaderCheck = Trim$(CStr(.Cells(TABLE_HEADER_ROW, 1).Value2))
        On Error GoTo 0
        If HeaderCheck = "Line #" Then
            .Columns(1).Delete Shift:=xlToLeft
        End If

        '--- Clear saved data so old column layout does not corrupt new layout ---
        Dim SavedDataSheet As Worksheet
        Set SavedDataSheet = FindWorksheet(ThisWorkbook, SAVED_SHEET)
        If Not SavedDataSheet Is Nothing Then
            SavedDataSheet.Cells.ClearContents
        End If

        '--- Preserve the save file path in R1 across the rebuild ---
        Dim SavedPath As String
        SavedPath = ReadCellText(.Range("R1"))

        '--- Clear and unmerge rows 1-6. Shapes in row 1 are untouched by ClearContents. ---
        On Error Resume Next
        .Range("A1:AC6").UnMerge
        On Error GoTo 0
        .Range("A1:AC6").ClearContents
        .Range("A1:AC6").ClearFormats

        '--- Row heights ---
        .Rows(1).RowHeight = 40
        .Rows("2:4").RowHeight = 22
        .Rows(5).RowHeight = 10
        .Rows(6).RowHeight = 6
        .Rows(TABLE_HEADER_ROW).RowHeight = 48

        '--- Column widths ---
        .Columns("A").ColumnWidth = 22
        .Columns("B").ColumnWidth = 20
        .Columns("C").ColumnWidth = 20
        .Columns("D").ColumnWidth = 18
        .Columns("E").ColumnWidth = 10
        .Columns("F").ColumnWidth = 10
        .Columns("G").ColumnWidth = 10
        .Columns("H").ColumnWidth = 24
        .Columns("I").ColumnWidth = 8
        .Columns("J").ColumnWidth = 8
        .Columns("K").ColumnWidth = 10
        .Columns("L").ColumnWidth = 10
        .Columns("M").ColumnWidth = 14
        .Columns("N").ColumnWidth = 10
        .Columns("O").ColumnWidth = 10
        .Columns("P").ColumnWidth = 12
        .Columns("Q").ColumnWidth = 10
        .Columns("R").ColumnWidth = 10
        .Columns("S").ColumnWidth = 12
        .Columns("T").ColumnWidth = 10
        .Columns("U").ColumnWidth = 12
        .Columns("V").ColumnWidth = 14
        .Columns("W").ColumnWidth = 10
        .Columns("X").ColumnWidth = 10
        .Columns("Y").ColumnWidth = 10
        .Columns("Z").ColumnWidth = 14
        .Columns("AA").ColumnWidth = 10
        .Columns("AB").ColumnWidth = 0.5
        .Columns("AC").ColumnWidth = 14

        '--- Row 1: white background across A1:AC1, "DBW TOOL" title in C1 ---
        With .Range("A1:AC1")
            .Interior.Pattern = xlSolid
            .Interior.Color = RGB(255, 255, 255)
            .Borders.LineStyle = xlNone
        End With
        With .Range("C1")
            .Value = "DBW TOOL"
            .Font.Name = "Calibri"
            .Font.Size = 22
            .Font.Bold = True
            .Font.Color = RGB(192, 0, 0)
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
        End With

        '--- Restore the save file path in R1 ---
        If Len(SavedPath) > 0 Then
            .Range("R1").NumberFormat = "@"
            .Range("R1").Value = SavedPath
        End If

        '--- Dashboard input panel rows 2-5 ---
        With .Range("A2:AC5")
            .Interior.Pattern = xlSolid
            .Interior.Color = RGB(255, 255, 255)
            .Borders.LineStyle = xlNone
        End With

        With .Range("A2:F5")
            .Interior.Pattern = xlSolid
            .Interior.Color = RGB(235, 241, 250)
            .Borders.LineStyle = xlNone
        End With

        FormatDashboardLabel .Range("A2"), "ACTIVITY SEQ#"
        FormatDashboardLabel .Range("A3"), "INVOICE REFERENCE"
        FormatDashboardLabel .Range("A4"), "CLIENT REFERENCE"

        FormatDashboardInput .Range("B2"), "@"
        FormatDashboardInput .Range(SEARCH_CELL), "@"
        .Range(SEARCH_CELL).Font.Bold = True
        FormatDashboardInput .Range("B4"), "@"

        FormatDashboardLabel .Range("D2"), "DEDUCTION AMOUNT"
        FormatDashboardLabel .Range("D3"), "PROMOTION TYPE"
        FormatDashboardLabel .Range("D4"), "CLIENT REFERENCE"

        FormatDashboardInput .Range("E2"), "#,##0.00"
        FormatDashboardInput .Range("E3"), "@"
        FormatDashboardInput .Range("E4"), "@"

        '--- Thin separator row 6 ---
        With .Range("A6:AC6")
            .Interior.Pattern = xlSolid
            .Interior.Color = RGB(68, 114, 196)
            .Borders.LineStyle = xlNone
        End With

        'Wire the single SAVE button
        ConfigureDBWActionButtons DashboardSheet

        '--- Table header row 7 ---
        With .Range( _
                .Cells(TABLE_HEADER_ROW, FIRST_DATA_COLUMN), _
                .Cells(TABLE_HEADER_ROW, DISPOSITION_COLUMN))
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
        .Cells(TABLE_HEADER_ROW, 12).Value = "Case Cost"
        .Cells(TABLE_HEADER_ROW, 13).Value = "Unit Cost"
        .Cells(TABLE_HEADER_ROW, COL_PPG_PROMO_FAMILY).Value = "PPG/Promo Family"
        .Cells(TABLE_HEADER_ROW, COL_DBW_GROUP).Value = "DBW Group"
        .Cells(TABLE_HEADER_ROW, 16).Value = "Per Case Allowance Rate"
        .Cells(TABLE_HEADER_ROW, COL_RATE).Value = "Per Unit Allowance Rate"
        .Cells(TABLE_HEADER_ROW, COL_QUANTITY).Value = "Qty"
        .Cells(TABLE_HEADER_ROW, 19).Value = "Fee"
        .Cells(TABLE_HEADER_ROW, COL_TOTAL).Value = "*Total"
        .Cells(TABLE_HEADER_ROW, COL_ALLOWANCE).Value = "Allowance Type"
        .Cells(TABLE_HEADER_ROW, 22).Value = "Division"
        .Cells(TABLE_HEADER_ROW, COL_CONTRACT).Value = "Contract #"
        .Cells(TABLE_HEADER_ROW, COL_CONTRACT_START_DATE).Value = "Contract Performance Start Date"
        .Cells(TABLE_HEADER_ROW, COL_CONTRACT_END_DATE).Value = "Contract Performance End Date"
        .Cells(TABLE_HEADER_ROW, COL_ACOSTA_EVENT).Value = "Acosta Event #"
        .Cells(TABLE_HEADER_ROW, COL_PROMO_ID).Value = "Promo ID"
        With .Cells(TABLE_HEADER_ROW, DISPOSITION_COLUMN)
            .Value = "Status"
            .HorizontalAlignment = xlCenter
        End With

        '--- Data rows 8-1000: alternating white / light blue ---
        Dim DataRow As Long
        For DataRow = FIRST_DATA_ROW To LAST_DATA_ROW
            With .Range( _
                    .Cells(DataRow, FIRST_DATA_COLUMN), _
                    .Cells(DataRow, DISPOSITION_COLUMN))
                .Interior.Pattern = xlSolid
                If DataRow Mod 2 = 0 Then
                    .Interior.Color = RGB(255, 255, 255)
                Else
                    .Interior.Color = RGB(221, 235, 247)
                End If
                .Font.Name = "Calibri"
                .Font.Size = 9
                .Font.Color = RGB(30, 30, 30)
            End With
        Next DataRow

        ApplyDispositionValidation DashboardSheet
        SyncDispositionColumnState DashboardSheet

        .Columns(DISPOSITION_COLUMN).Hidden = False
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
        Err.Raise vbObjectError + 1400, "PopulateDBWHeaderFromActivity", _
            "The DBW worksheet was not supplied."
    End If

    RequestedActivity = NormalizeKeyPart(ActivitySequence)
    If Len(RequestedActivity) = 0 Then Exit Function

    Set LookupSheet = RequiredWorksheet(DBWSheet.Parent, LOOKUP_SHEET)

    HeaderRow = 1

    ActivityColumn = FindColumn(LookupSheet, HeaderRow, _
        Array("Activityseq", "Activity Seq", "Activity Sequence"))
    InvoiceReferenceColumn = FindColumn(LookupSheet, HeaderRow, _
        Array("ClientCustDeductionRef", "Client Customer Deduction Ref", "Invoice Reference"))
    ClientReferenceColumn = FindColumn(LookupSheet, HeaderRow, _
        Array("ClientDeductionRef", "Client Deduction Ref", "Client Reference"))
    DeductionAmountColumn = FindColumn(LookupSheet, HeaderRow, _
        Array("DisputeAmount", "DeductionAmtOutstanding", "Deduction Amount"))
    PromotionTypeColumn = FindColumn(LookupSheet, HeaderRow, _
        Array("PromotionType", "Promotion Type"))

    RequireColumn ActivityColumn, "Activityseq"
    RequireColumn InvoiceReferenceColumn, "ClientCustDeductionRef"
    RequireColumn ClientReferenceColumn, "ClientDeductionRef"
    RequireColumn DeductionAmountColumn, "DisputeAmount"
    RequireColumn PromotionTypeColumn, "PromotionType"

    LastLookupRow = LookupSheet.Cells(LookupSheet.Rows.Count, ActivityColumn).End(xlUp).Row

    For CurrentRow = HeaderRow + 1 To LastLookupRow

        CurrentActivity = NormalizeKeyPart( _
            ReadCellText(LookupSheet.Cells(CurrentRow, ActivityColumn)))

        If StrComp(CurrentActivity, RequestedActivity, vbTextCompare) = 0 Then

            InvoiceReference = ReadCellText(LookupSheet.Cells(CurrentRow, InvoiceReferenceColumn))

            WriteText DBWSheet.Range("B3"), InvoiceReference
            WriteText DBWSheet.Range("B4"), _
                ReadCellText(LookupSheet.Cells(CurrentRow, ClientReferenceColumn))
            CopyValue LookupSheet.Cells(CurrentRow, DeductionAmountColumn), DBWSheet.Range("E2")
            DBWSheet.Range("E2").NumberFormat = "#,##0.00"
            WriteText DBWSheet.Range("E3"), _
                ReadCellText(LookupSheet.Cells(CurrentRow, PromotionTypeColumn))

            PopulateDBWHeaderFromActivity = InvoiceReference
            Exit Function

        End If

    Next CurrentRow

    DBWSheet.Range("B3,B4,E2,E3").ClearContents
    ClearInvoiceOutput DBWSheet

    Err.Raise vbObjectError + 1401, "PopulateDBWHeaderFromActivity", _
        "Activity Sequence '" & ActivitySequence & _
        "' was not found in Dispute Summary Report."

End Function

'=========================================================
' DBW HEADER AND LINE HISTORY
'=========================================================
'The "DBW History" sheet lives ONLY in the separate save file (path in R1).
'Nothing is added to this workbook.

'Opens the save file (or creates it with a "DBW History" sheet when allowed).
'Returns Nothing when the file does not exist and CreateIfMissing is False.
Private Function OpenHistoryBook( _
    ByVal FilePath As String, _
    ByVal CreateIfMissing As Boolean, _
    ByVal OpenReadOnly As Boolean, _
    ByRef WasAlreadyOpen As Boolean) As Workbook

    Const XL_TEMPLATE_WORKSHEET As Long = -4167  'xlWBATWorksheet
    Const XL_OPEN_XML_WORKBOOK As Long = 51      'xlOpenXMLWorkbook

    Dim CandidateBook As Workbook

    For Each CandidateBook In Application.Workbooks
        If StrComp(CandidateBook.FullName, FilePath, vbTextCompare) = 0 Then
            Set OpenHistoryBook = CandidateBook
            WasAlreadyOpen = True
            Exit Function
        End If
    Next CandidateBook

    If Len(Dir(FilePath)) > 0 Then
        Set OpenHistoryBook = Workbooks.Open( _
            Filename:=FilePath, ReadOnly:=OpenReadOnly, UpdateLinks:=0, AddToMru:=False)
    ElseIf CreateIfMissing Then
        Set OpenHistoryBook = Workbooks.Add(Template:=XL_TEMPLATE_WORKSHEET)
        OpenHistoryBook.Worksheets(1).Name = HISTORY_SHEET
        OpenHistoryBook.SaveAs Filename:=FilePath, FileFormat:=XL_OPEN_XML_WORKBOOK
    End If

End Function

'Makes sure the save file has the "DBW History" sheet with its headers.
Private Function PrepareHistorySheet( _
    ByVal HistoryBook As Workbook) As Worksheet

    Dim HistorySheet As Worksheet

    Set HistorySheet = FindWorksheet(HistoryBook, HISTORY_SHEET)

    'A sheet that still has the previous 7-column layout is kept under another name.
    If Not HistorySheet Is Nothing Then
        If StrComp(Trim$(CStr(HistorySheet.Cells(1, 1).Value2)), "Invoice Reference", vbTextCompare) = 0 Then
            HistorySheet.Name = HISTORY_SHEET & " (old layout)"
            Set HistorySheet = Nothing
        End If
    End If

    If HistorySheet Is Nothing Then
        Set HistorySheet = HistoryBook.Worksheets.Add( _
            After:=HistoryBook.Worksheets(HistoryBook.Worksheets.Count))
        HistorySheet.Name = HISTORY_SHEET
    End If

    With HistorySheet
        .Range(.Cells(1, 1), .Cells(1, HISTORY_COLUMN_COUNT)).Value = HistoryHeaders()
        .Rows(1).Font.Bold = True
    End With

    Set PrepareHistorySheet = HistorySheet

End Function

'The 46 headers of the DBW History sheet in the save file (A:AT), in order.
Private Function HistoryHeaders() As Variant

    HistoryHeaders = Array( _
        "ACTIVITY SEQ#", "DEDUCTION AMOUNT", "INVOICE REFERENCE", "Line #", "Claim Line #", _
        "Client Sign On", "Customer Sign On", "Item Code", "10-Digit Case UPC", "5-Digit Case UPC", _
        "10-Digit Item UPC", "5-Digit Item UPC", "Product Description", "Pack", "Size", _
        "Case Cost", "Unit Cost", "PPG/Promo Family", "Category", "DBW Group", _
        "Per Case Allowance Rate", "Per Unit Allowance Rate", "Qty", "Fee", "*Total", _
        "Reason or Deduction Type", "Allowance Type", "Invoice Performance Start Date", _
        "Invoice Performance End Date", "Division", "Contract #", "Contract Performance Start Date", _
        "Contract Performance End Date", "Contract Validation", "Shipped Cases", _
        "Shipment Report Validation", "Acosta Event #", "Promo ID", "Remaining Fund", _
        "Promo Fund Status", "Check Remit", "Status", "Client Reference", "Promotion Type", _
        "Saved At", "Saved By")

End Function

'Maps each DBW header (row 7, A:AC) to its column number, keyed by NormalizeHeader text.
Private Function DBWHeaderColumns( _
    ByVal DBWSheet As Worksheet) As Object

    Dim Result As Object
    Dim ColumnNumber As Long
    Dim HeaderKey As String

    Set Result = CreateObject("Scripting.Dictionary")

    For ColumnNumber = 1 To DISPOSITION_COLUMN
        HeaderKey = NormalizeHeader(HeaderCellText(DBWSheet.Cells(TABLE_HEADER_ROW, ColumnNumber)))
        If Len(HeaderKey) > 0 Then
            If Not Result.Exists(HeaderKey) Then Result.Add HeaderKey, ColumnNumber
        End If
    Next ColumnNumber

    Set DBWHeaderColumns = Result

End Function

'Line # for every DBW row, matched against the Invoice Report: the position of the row's
'source record among the Invoice Report lines of the invoice (1, 2, 3 ...). Rows with no
'matching Invoice Report record get no entry (their Line # stays blank in the save file).
'Returns a dictionary of DBW row number -> Line #.
Private Function BuildLineNumbers( _
    ByVal DBWSheet As Worksheet, _
    ByVal InvoiceReference As String, _
    ByVal LastLineRow As Long) As Object

    Dim Result As Object
    Dim SourceSheet As Worksheet
    Dim HeaderRow As Long
    Dim InvoiceColumn As Long
    Dim LastSourceRow As Long
    Dim InvoiceValues As Variant
    Dim LineRank() As Long
    Dim MatchCount As Long
    Dim SourceIndex As Long
    Dim SourceRow As Long
    Dim CurrentRow As Long

    Set Result = CreateObject("Scripting.Dictionary")

    Set SourceSheet = FindWorksheet(DBWSheet.Parent, SOURCE_SHEET)
    If Not SourceSheet Is Nothing Then
        HeaderRow = FindHeaderRow(SourceSheet)
        If HeaderRow > 0 Then
            InvoiceColumn = FindColumn(SourceSheet, HeaderRow, _
                Array("Invoice Reference", "Invoice Number", "Invoice #"))
        End If
    End If

    If InvoiceColumn > 0 Then
        LastSourceRow = SourceSheet.Cells(SourceSheet.Rows.Count, InvoiceColumn).End(xlUp).Row
        If LastSourceRow > HeaderRow Then
            'Read one extra row so the result is always a 2-D array.
            InvoiceValues = SourceSheet.Range( _
                SourceSheet.Cells(HeaderRow + 1, InvoiceColumn), _
                SourceSheet.Cells(LastSourceRow + 1, InvoiceColumn)).Value2
            ReDim LineRank(1 To UBound(InvoiceValues, 1))

            For SourceIndex = 1 To LastSourceRow - HeaderRow
                If InvoiceMatches(SafeVariantText(InvoiceValues(SourceIndex, 1)), InvoiceReference) Then
                    MatchCount = MatchCount + 1
                    LineRank(SourceIndex) = MatchCount
                End If
            Next SourceIndex
        End If
    End If

    For CurrentRow = FIRST_DATA_ROW To LastLineRow
        If HasSaveableData(DBWSheet, CurrentRow) Then
            SourceRow = CLng(Val(DBWSheet.Cells(CurrentRow, SOURCE_ROW_COLUMN).Value2))
            If MatchCount > 0 And SourceRow > HeaderRow And SourceRow <= LastSourceRow Then
                If LineRank(SourceRow - HeaderRow) > 0 Then
                    Result(CurrentRow) = LineRank(SourceRow - HeaderRow)
                End If
            End If
        End If
    Next CurrentRow

    Set BuildLineNumbers = Result

End Function

'Claim Line #: the position of the invoice's record among the Dispute Summary Report records
'of the Activity Seq# (1 = first record). Returns 0 when there is no matching record.
Private Function FindClaimLineNumber( _
    ByVal DBWSheet As Worksheet, _
    ByVal ActivitySequence As String, _
    ByVal InvoiceReference As String) As Long

    Dim LookupSheet As Worksheet
    Dim ActivityColumn As Long
    Dim InvoiceColumn As Long
    Dim LastLookupRow As Long
    Dim ActivityValues As Variant
    Dim InvoiceValues As Variant
    Dim RowIndex As Long
    Dim SeenCount As Long

    If Len(NormalizeKeyPart(ActivitySequence)) = 0 Then Exit Function

    Set LookupSheet = FindWorksheet(DBWSheet.Parent, LOOKUP_SHEET)
    If LookupSheet Is Nothing Then Exit Function

    ActivityColumn = FindColumn(LookupSheet, 1, _
        Array("Activityseq", "Activity Seq", "Activity Sequence", "ActivitySeq"))
    InvoiceColumn = FindColumn(LookupSheet, 1, _
        Array("ClientCustDeductionRef", "Client Customer Deduction Ref", "Invoice Reference", "Invoice #"))
    If ActivityColumn = 0 Or InvoiceColumn = 0 Then Exit Function

    LastLookupRow = LookupSheet.Cells(LookupSheet.Rows.Count, ActivityColumn).End(xlUp).Row
    If LastLookupRow < 2 Then Exit Function

    ActivityValues = LookupSheet.Range(LookupSheet.Cells(2, ActivityColumn), _
        LookupSheet.Cells(LastLookupRow + 1, ActivityColumn)).Value2
    InvoiceValues = LookupSheet.Range(LookupSheet.Cells(2, InvoiceColumn), _
        LookupSheet.Cells(LastLookupRow + 1, InvoiceColumn)).Value2

    For RowIndex = 1 To LastLookupRow - 1
        If StrComp(NormalizeKeyPart(SafeVariantText(ActivityValues(RowIndex, 1))), _
                   NormalizeKeyPart(ActivitySequence), vbTextCompare) = 0 Then
            SeenCount = SeenCount + 1
            If InvoiceMatches(SafeVariantText(InvoiceValues(RowIndex, 1)), InvoiceReference) Then
                FindClaimLineNumber = SeenCount
                Exit Function
            End If
        End If
    Next RowIndex

End Function

'Writes one value into the save file. Text keeps text format (no number conversion);
'numbers and dates keep the number format they have in the DBW sheet.
Private Sub PutHistoryValue( _
    ByVal DestinationCell As Range, _
    ByVal NewValue As Variant, _
    ByVal SourceNumberFormat As String)

    If IsError(NewValue) Or IsEmpty(NewValue) Or IsNull(NewValue) Then
        DestinationCell.ClearContents
    ElseIf VarType(NewValue) = vbString Then
        'A failed lookup ("Not Found") is not a result, so it is saved as blank.
        If Len(Trim$(NewValue)) = 0 Or StrComp(Trim$(NewValue), "Not Found", vbTextCompare) = 0 Then
            DestinationCell.ClearContents
        Else
            DestinationCell.NumberFormat = "@"
            DestinationCell.Value = NewValue
        End If
    Else
        DestinationCell.NumberFormat = SourceNumberFormat
        DestinationCell.Value = NewValue
    End If

End Sub

'Saves every DBW line (the screenshot columns plus Line # and Claim Line #, together with the
'header fields) as one row each on the "DBW History" sheet of the single save file in R1
'(Box / shared drive). A line already in the file (same Activity Seq#, Invoice Reference and
'Line #) is updated in place; other rows and columns the tool has no data for are left alone.
'Returns the number of lines written. Does nothing when R1 is blank.
Private Function WriteHeaderHistory( _
    ByVal DBWSheet As Worksheet, _
    ByVal InvoiceReference As String) As Long

    Dim FilePath As String
    Dim FolderPath As String
    Dim HistoryBook As Workbook
    Dim HistorySheet As Worksheet
    Dim WasAlreadyOpen As Boolean
    Dim OriginalAlerts As Boolean
    Dim ErrorNumber As Long
    Dim ErrorDescription As String

    Dim ActivitySeq As String
    Dim ClaimLine As Long
    Dim LastLineRow As Long
    Dim LineNumbers As Object
    Dim DBWColumns As Object
    Dim ExistingRows As Object
    Dim HeaderKeys() As String
    Dim HeaderList As Variant
    Dim SavedAt As Date
    Dim SavedBy As String

    Dim SourceSheet As Worksheet
    Dim SourceHeaderRow As Long
    Dim PerformanceStartColumn As Long
    Dim PerformanceEndColumn As Long

    Dim ExistingValues As Variant
    Dim ExistingCount As Long
    Dim NextHistoryRow As Long
    Dim CurrentRow As Long
    Dim HistoryRow As Long
    Dim HeaderIndex As Long
    Dim LineNumber As Long
    Dim RowKey As String
    Dim SourceRow As Long
    Dim SourceColumn As Long
    Dim SourceCell As Range
    Dim DestinationCell As Range

    If Len(InvoiceReference) = 0 Then Exit Function

    FilePath = ResolveSaveFilePath(DBWSheet)
    If Len(FilePath) = 0 Then Exit Function

    FolderPath = Left$(FilePath, InStrRev(FilePath, "\") - 1)
    If Len(FolderPath) = 0 Or Len(Dir(FolderPath, vbDirectory)) = 0 Then
        Err.Raise vbObjectError + 1700, "WriteHeaderHistory", _
            "The folder in R1 was not found: " & FolderPath
    End If

    LastLineRow = LastRowWithLineData(DBWSheet)
    If LastLineRow > LAST_DATA_ROW Then LastLineRow = LAST_DATA_ROW
    If LastLineRow < FIRST_DATA_ROW Then
        Err.Raise vbObjectError + 1705, "WriteHeaderHistory", _
            "There are no DBW lines to save. Search for an Activity Seq# or Invoice Reference first."
    End If

    ActivitySeq = ReadCellText(DBWSheet.Range("B2"))
    ClaimLine = FindClaimLineNumber(DBWSheet, ActivitySeq, InvoiceReference)
    Set LineNumbers = BuildLineNumbers(DBWSheet, InvoiceReference, LastLineRow)
    Set DBWColumns = DBWHeaderColumns(DBWSheet)
    SavedAt = Now
    SavedBy = CurrentUserName()

    HeaderList = HistoryHeaders()
    ReDim HeaderKeys(0 To HISTORY_COLUMN_COUNT - 1)
    For HeaderIndex = 0 To HISTORY_COLUMN_COUNT - 1
        HeaderKeys(HeaderIndex) = NormalizeHeader(CStr(HeaderList(HeaderIndex)))
    Next HeaderIndex

    'Invoice performance dates come from the Invoice Report record of each line.
    Set SourceSheet = FindWorksheet(DBWSheet.Parent, SOURCE_SHEET)
    If Not SourceSheet Is Nothing Then
        SourceHeaderRow = FindHeaderRow(SourceSheet)
        If SourceHeaderRow > 0 Then
            PerformanceStartColumn = FindColumn(SourceSheet, SourceHeaderRow, _
                Array("Performance Start Date", "Invoice Performance Start Date"))
            PerformanceEndColumn = FindColumn(SourceSheet, SourceHeaderRow, _
                Array("Performance End Date", "Invoice Performance End Date"))
        End If
    End If

    OriginalAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False

    On Error GoTo ErrorHandler

    Set HistoryBook = OpenHistoryBook(FilePath, True, False, WasAlreadyOpen)
    Set HistorySheet = PrepareHistorySheet(HistoryBook)

    'Index the lines already in the file by Activity Seq# | Invoice Reference | Line #.
    Set ExistingRows = CreateObject("Scripting.Dictionary")
    NextHistoryRow = NextUsedRow(HistorySheet)
    ExistingCount = NextHistoryRow - 2

    If ExistingCount > 0 Then
        'Read one extra row so the result is always a 2-D array.
        ExistingValues = HistorySheet.Range( _
            HistorySheet.Cells(2, 1), _
            HistorySheet.Cells(NextHistoryRow, HIST_COL_DESCRIPTION)).Value2

        For HistoryRow = 1 To ExistingCount
            RowKey = NormalizeKeyPart(SafeVariantText(ExistingValues(HistoryRow, HIST_COL_ACTIVITY))) & "|" & _
                     NormalizeKeyPart(SafeVariantText(ExistingValues(HistoryRow, HIST_COL_INVOICE))) & "|" & _
                     NormalizeKeyPart(SafeVariantText(ExistingValues(HistoryRow, HIST_COL_LINE)))
            'A line with no Line # is told apart by its Item Code and Product Description.
            If Len(NormalizeKeyPart(SafeVariantText(ExistingValues(HistoryRow, HIST_COL_LINE)))) = 0 Then
                RowKey = RowKey & "|" & _
                    NormalizeKeyPart(SafeVariantText(ExistingValues(HistoryRow, HIST_COL_ITEM_CODE))) & "|" & _
                    NormalizeKeyPart(SafeVariantText(ExistingValues(HistoryRow, HIST_COL_DESCRIPTION)))
            End If
            If Not ExistingRows.Exists(RowKey) Then ExistingRows.Add RowKey, HistoryRow + 1
        Next HistoryRow
    End If

    For CurrentRow = FIRST_DATA_ROW To LastLineRow

        If HasSaveableData(DBWSheet, CurrentRow) Then

            LineNumber = 0
            If LineNumbers.Exists(CurrentRow) Then LineNumber = CLng(LineNumbers(CurrentRow))

            RowKey = NormalizeKeyPart(ActivitySeq) & "|" & NormalizeKeyPart(InvoiceReference) & "|"
            If LineNumber > 0 Then
                RowKey = RowKey & CStr(LineNumber)
            Else
                RowKey = RowKey & "|" & _
                    NormalizeKeyPart(ReadCellText(DBWSheet.Cells(CurrentRow, COL_ITEM_CODE))) & "|" & _
                    NormalizeKeyPart(ReadCellText(DBWSheet.Cells(CurrentRow, COL_DESCRIPTION)))
            End If

            If ExistingRows.Exists(RowKey) Then
                HistoryRow = CLng(ExistingRows(RowKey))
            Else
                HistoryRow = NextHistoryRow
                NextHistoryRow = NextHistoryRow + 1
                ExistingRows.Add RowKey, HistoryRow
            End If

            SourceRow = CLng(Val(DBWSheet.Cells(CurrentRow, SOURCE_ROW_COLUMN).Value2))

            For HeaderIndex = 0 To HISTORY_COLUMN_COUNT - 1

                Set DestinationCell = HistorySheet.Cells(HistoryRow, HeaderIndex + 1)

                Select Case HeaderKeys(HeaderIndex)
                    Case "activityseq"
                        PutHistoryValue DestinationCell, ActivitySeq, "@"
                    Case "deductionamount"
                        PutHistoryValue DestinationCell, DBWSheet.Range("E2").Value2, "#,##0.00"
                    Case "invoicereference"
                        PutHistoryValue DestinationCell, InvoiceReference, "@"
                    Case "line"
                        If LineNumber > 0 Then
                            PutHistoryValue DestinationCell, LineNumber, "General"
                        Else
                            DestinationCell.ClearContents
                        End If
                    Case "claimline"
                        If ClaimLine > 0 Then
                            PutHistoryValue DestinationCell, ClaimLine, "General"
                        Else
                            DestinationCell.ClearContents
                        End If
                    Case "clientreference"
                        PutHistoryValue DestinationCell, ReadCellText(DBWSheet.Range("B4")), "@"
                    Case "promotiontype"
                        PutHistoryValue DestinationCell, ReadCellText(DBWSheet.Range("E3")), "@"
                    Case "savedat"
                        PutHistoryValue DestinationCell, SavedAt, "yyyy-mm-dd hh:mm:ss"
                    Case "savedby"
                        PutHistoryValue DestinationCell, SavedBy, "@"
                    Case "invoiceperformancestartdate", "invoiceperformanceenddate"
                        If HeaderKeys(HeaderIndex) = "invoiceperformancestartdate" Then
                            SourceColumn = PerformanceStartColumn
                        Else
                            SourceColumn = PerformanceEndColumn
                        End If
                        If SourceColumn > 0 And SourceRow > SourceHeaderRow Then
                            Set SourceCell = SourceSheet.Cells(SourceRow, SourceColumn)
                            PutHistoryValue DestinationCell, SourceCell.Value2, SourceCell.NumberFormat
                        End If
                    Case Else
                        'DBW columns (Client Sign On ... Promo ID, Status) are matched by header name.
                        'Columns the tool has no data for are left as they are in the file.
                        If DBWColumns.Exists(HeaderKeys(HeaderIndex)) Then
                            Set SourceCell = DBWSheet.Cells(CurrentRow, CLng(DBWColumns(HeaderKeys(HeaderIndex))))
                            PutHistoryValue DestinationCell, SourceCell.Value2, SourceCell.NumberFormat
                        End If
                End Select

            Next HeaderIndex

            WriteHeaderHistory = WriteHeaderHistory + 1

        End If

    Next CurrentRow

    HistoryBook.Save
    If Not WasAlreadyOpen Then HistoryBook.Close SaveChanges:=False

    Application.DisplayAlerts = OriginalAlerts
    ThisWorkbook.Activate
    Exit Function

ErrorHandler:

    ErrorNumber = Err.Number
    ErrorDescription = Err.Description

    On Error Resume Next
    If Not HistoryBook Is Nothing And Not WasAlreadyOpen Then HistoryBook.Close SaveChanges:=False
    Application.DisplayAlerts = OriginalAlerts
    ThisWorkbook.Activate
    On Error GoTo 0

    Err.Raise ErrorNumber, "WriteHeaderHistory", ErrorDescription

End Function

'Saves every populated DBW row (with check marks) and returns the count.
Private Function SaveAllDBWRows( _
    ByVal DBWSheet As Worksheet) As Long

    Dim LastPopulatedRow As Long
    Dim CurrentRow As Long

    LastPopulatedRow = LastRowWithLineData(DBWSheet)
    If LastPopulatedRow > LAST_DATA_ROW Then LastPopulatedRow = LAST_DATA_ROW

    If LastPopulatedRow >= FIRST_DATA_ROW Then
        For CurrentRow = FIRST_DATA_ROW To LastPopulatedRow
            If HasSaveableData(DBWSheet, CurrentRow) Then
                RefreshPPGPromoFamilyForRow DBWSheet, CurrentRow
                SaveDBWRow DBWSheet, CurrentRow
                SaveAllDBWRows = SaveAllDBWRows + 1
            End If
        Next CurrentRow
    End If

End Function

'=========================================================
' SAVE BUTTON
' Writes the header (B2, B3, B4, E2, E3) to the "DBW History" sheet of the
' separate save file in R1. Nothing is added to or saved in this workbook.
'=========================================================
Public Sub SaveDBWHistory()

    Dim DBWSheet As Worksheet
    Dim InvoiceReference As String
    Dim ActivitySequence As String
    Dim SavedFilePath As String
    Dim LinesSaved As Long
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
        MsgBox "Enter an Activity Sequence in B2 before saving.", _
            vbExclamation, "Activity Sequence Required"
        Exit Sub
    End If

    OriginalEvents = Application.EnableEvents
    OriginalScreenUpdating = Application.ScreenUpdating
    SettingsCaptured = True

    Application.EnableEvents = False
    Application.ScreenUpdating = False

    'Only the DBW History sheet is written, to the separate file in R1.
    'No sheet is added to this workbook and this workbook is not saved.
    SavedFilePath = ResolveSaveFilePath(DBWSheet)
    If Len(SavedFilePath) = 0 Then
        Err.Raise vbObjectError + 1703, "SaveDBWHistory", _
            "Enter the save file folder or path in R1 before saving."
    End If
    If Len(InvoiceReference) = 0 Then
        Err.Raise vbObjectError + 1704, "SaveDBWHistory", _
            "Enter an Invoice Reference in B3 before saving."
    End If

    LinesSaved = WriteHeaderHistory(DBWSheet, InvoiceReference)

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
            LinesSaved & " line(s) were saved for Invoice Reference " & InvoiceReference & _
            " (Activity Sequence " & ActivitySequence & ")." & vbCrLf & vbCrLf & _
            "Saved to the DBW History sheet of the single save file (DBW workbook not saved):" & _
            vbCrLf & SavedFilePath, _
            vbInformation, "DBW History Saved"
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

    MsgBox "The DBW history could not be saved." & vbCrLf & vbCrLf & _
        "Error " & ErrorNumber & ": " & ErrorDescription, _
        vbCritical, "DBW History Save Error"

End Sub

Public Sub RestoreDBWHeaderHistory( _
    ByVal DBWSheet As Worksheet, _
    ByVal InvoiceReference As String)

    Dim FilePath As String
    Dim HistoryBook As Workbook
    Dim HistorySheet As Worksheet
    Dim HistoryRow As Long
    Dim WasAlreadyOpen As Boolean
    Dim OriginalAlerts As Boolean
    Dim ErrorNumber As Long
    Dim ErrorDescription As String

    If DBWSheet Is Nothing Then Exit Sub

    InvoiceReference = Trim$(InvoiceReference)
    If Len(InvoiceReference) = 0 Then Exit Sub

    'Read the header from the DBW History sheet in the separate save file (R1).
    FilePath = ResolveSaveFilePath(DBWSheet)
    If Len(FilePath) = 0 Then Exit Sub
    If Len(Dir(FilePath)) = 0 Then Exit Sub          'first save: nothing to load yet

    OriginalAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False

    On Error GoTo ErrorHandler

    Set HistoryBook = OpenHistoryBook(FilePath, False, True, WasAlreadyOpen)
    If HistoryBook Is Nothing Then GoTo CleanUp

    Set HistorySheet = FindWorksheet(HistoryBook, HISTORY_SHEET)
    If HistorySheet Is Nothing Then GoTo CleanUp

    'Only the current 46-column layout can be read (it starts with ACTIVITY SEQ#).
    If StrComp(Trim$(ReadCellText(HistorySheet.Cells(1, HIST_COL_ACTIVITY))), _
               CStr(HistoryHeaders()(0)), vbTextCompare) <> 0 Then GoTo CleanUp

    HistoryRow = FindDBWHistoryRow(HistorySheet, InvoiceReference)
    If HistoryRow = 0 Then GoTo CleanUp

    With DBWSheet
        .Range("B2").NumberFormat = "@"
        .Range("B2").Value = HistorySheet.Cells(HistoryRow, HIST_COL_ACTIVITY).Value
        .Range("B4").NumberFormat = "@"
        .Range("B4").Value = HistorySheet.Cells(HistoryRow, HIST_COL_CLIENT_REF).Value
        .Range("E2").Value = HistorySheet.Cells(HistoryRow, HIST_COL_AMOUNT).Value
        .Range("E2").NumberFormat = "#,##0.00"
        .Range("E3").Value = HistorySheet.Cells(HistoryRow, HIST_COL_PROMO_TYPE).Value
    End With

CleanUp:

    On Error Resume Next
    If Not HistoryBook Is Nothing And Not WasAlreadyOpen Then HistoryBook.Close SaveChanges:=False
    Application.DisplayAlerts = OriginalAlerts
    ThisWorkbook.Activate
    DBWSheet.Activate
    On Error GoTo 0

    If ErrorNumber <> 0 Then
        Err.Raise ErrorNumber, "RestoreDBWHeaderHistory", ErrorDescription
    End If

    Exit Sub

ErrorHandler:

    ErrorNumber = Err.Number
    ErrorDescription = Err.Description
    Resume CleanUp

End Sub

Private Function FindDBWHistoryRow( _
    ByVal HistorySheet As Worksheet, _
    ByVal InvoiceReference As String) As Long

    Dim FoundCell As Range

    Set FoundCell = HistorySheet.Columns(HIST_COL_INVOICE).Find( _
        What:=InvoiceReference, _
        After:=HistorySheet.Cells(1, HIST_COL_INVOICE), _
        LookIn:=xlValues, _
        LookAt:=xlWhole, _
        SearchOrder:=xlByRows, _
        SearchDirection:=xlNext, _
        MatchCase:=False)

    If Not FoundCell Is Nothing Then
        FindDBWHistoryRow = FoundCell.Row
    End If

End Function

'=========================================================
' SINGLE SAVE BUTTON
'=========================================================
Private Sub ConfigureDBWActionButtons( _
    ByVal DBWSheet As Worksheet)

    Const OLD_BUTTON_NAME As String = "btnSaveDBWHistory"
    Const BTN_RTC As String = "btnReadyToClear"
    Const BTN_INV As String = "btnInvalid"
    Const BTN_NT As String = "btnNonTrade"
    Const BTN_SEARCH As String = "btnSearchDBW"
    Const BUTTON_OFFSET As Double = 30

    Dim CurrentShape As Shape
    Dim SaveShape As Shape
    Dim SearchShape As Shape
    Dim SaveButtonFound As Boolean

    If DBWSheet Is Nothing Then Exit Sub

    'Remove legacy / extra generated buttons so only SAVE remains.
    On Error Resume Next
    DBWSheet.Shapes(OLD_BUTTON_NAME).Delete
    DBWSheet.Shapes(BTN_RTC).Delete
    DBWSheet.Shapes(BTN_INV).Delete
    DBWSheet.Shapes(BTN_NT).Delete
    DBWSheet.Shapes(BTN_SEARCH).Delete
    On Error GoTo 0

    For Each CurrentShape In DBWSheet.Shapes
        If StrComp(Trim$(ShapeDisplayedText(CurrentShape)), "SAVE", vbTextCompare) = 0 Then
            CurrentShape.OnAction = "'" & ThisWorkbook.Name & "'!SaveDBWHistory"
            Set SaveShape = CurrentShape
            SaveButtonFound = True
            Exit For
        End If
    Next CurrentShape

    If Not SaveButtonFound Then
        Err.Raise vbObjectError + 1500, "ConfigureDBWActionButtons", _
            "The existing SAVE button was not found on the DBW worksheet."
    End If

    'Position the SAVE button.
    SaveShape.Left = DBWSheet.Columns("I").Left + BUTTON_OFFSET

    'SEARCH button to the right of SAVE (same size and row), runs SearchDBW.
    Set SearchShape = DBWSheet.Shapes.AddShape( _
        msoShapeRoundedRectangle, _
        SaveShape.Left + SaveShape.Width + 6, _
        SaveShape.Top, _
        SaveShape.Width, _
        SaveShape.Height)

    SearchShape.Name = BTN_SEARCH
    SearchShape.OnAction = "'" & ThisWorkbook.Name & "'!SearchDBW"
    SearchShape.Fill.ForeColor.RGB = RGB(31, 78, 121)
    SearchShape.Line.Visible = msoFalse

    With SearchShape.TextFrame
        .HorizontalAlignment = xlHAlignCenter
        .VerticalAlignment = xlVAlignCenter
    End With

    With SearchShape.TextFrame.Characters
        .Text = "SEARCH"
        .Font.Name = "Calibri"
        .Font.Size = 8
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
    End With

End Sub

'=========================================================
' SEARCH BUTTON
' Loads the Activity Seq# (B2) or Invoice Reference (B3) on demand,
' including the saved data from the save file in R1.
'=========================================================
Public Sub SearchDBW()

    Dim SheetObject As Object

    On Error GoTo ErrorHandler

    Set SheetObject = RequiredWorksheet(ThisWorkbook, DBW_SHEET)
    SheetObject.RunSearch
    Exit Sub

ErrorHandler:

    Application.EnableEvents = True
    Application.ScreenUpdating = True

    MsgBox "The search could not be completed." & vbCrLf & vbCrLf & _
        "Error " & Err.Number & ": " & Err.Description, vbCritical, "Search Error"

End Sub

'=========================================================
' CLEAR BUTTON
' Empties the search cells (B2, B3, B4, E2, E3) and the loaded lines.
' Saved data (hidden sheet and the save file in R1) is not touched.
'=========================================================
Public Sub ClearDBW()

    Dim SheetObject As Object

    On Error GoTo ErrorHandler

    Set SheetObject = RequiredWorksheet(ThisWorkbook, DBW_SHEET)
    SheetObject.RunClear
    Exit Sub

ErrorHandler:

    Application.EnableEvents = True
    Application.ScreenUpdating = True

    MsgBox "The DBW sheet could not be cleared." & vbCrLf & vbCrLf & _
        "Error " & Err.Number & ": " & Err.Description, vbCritical, "Clear Error"

End Sub


'Adds the SEARCH button to an existing workbook without a full dashboard rebuild
'(a rebuild clears the saved data). Run once via Alt+F8.
Public Sub AddSearchButton()

    Dim DBWSheet As Worksheet

    On Error GoTo ErrorHandler

    Set DBWSheet = RequiredWorksheet(ThisWorkbook, DBW_SHEET)
    ConfigureDBWActionButtons DBWSheet

    MsgBox "The SEARCH button was added next to SAVE.", vbInformation, "Search Button"
    Exit Sub

ErrorHandler:

    MsgBox "The SEARCH button could not be added." & vbCrLf & vbCrLf & _
        "Error " & Err.Number & ": " & Err.Description, vbCritical, "Search Button Error"

End Sub


Private Function ShapeDisplayedText( _
    ByVal TargetShape As Shape) As String

    If TargetShape Is Nothing Then Exit Function

    On Error Resume Next

    ShapeDisplayedText = Trim$(TargetShape.TextFrame2.TextRange.Text)

    If Len(ShapeDisplayedText) = 0 Then
        ShapeDisplayedText = Trim$(TargetShape.TextFrame.Characters.Text)
    End If

    On Error GoTo 0

End Function

'=========================================================
' OPTIONAL MACROS (run via Alt+F8): process rows by Disposition
'=========================================================
Public Sub ProcessSelectedReadyToClear()
    ProcessCheckedRows DISPOSITION_CLEAR, READY_TO_CLEAR_SHEET, "CLEARED", "Clear", False
End Sub

Public Sub ProcessSelectedNonTrade()
    ProcessCheckedRows DISPOSITION_NON_TRADE, NON_TRADE_SHEET, "NON TRADE", "Non Trade", False
End Sub

Public Sub ProcessSelectedInvalid()
    ProcessCheckedRows DISPOSITION_INVALID, INVALID_SHEET, "INVALID", "Invalid", True
End Sub

'Processes every DBW row whose Status dropdown (column AC) equals DispositionValue.
Private Sub ProcessCheckedRows( _
    ByVal DispositionValue As String, _
    ByVal ArchiveSheetName As String, _
    ByVal StatusValue As String, _
    ByVal Caption As String, _
    ByVal AskReason As Boolean)

    Dim DBWSheet As Worksheet
    Dim CurrentRow As Long
    Dim LastRow As Long
    Dim CheckedRows() As Long
    Dim CheckedCount As Long
    Dim ProcessedCount As Long
    Dim Reason As String
    Dim ReasonResponse As Variant
    Dim SkippedMessages As String
    Dim OriginalEvents As Boolean
    Dim OriginalScreenUpdating As Boolean
    Dim ErrorNumber As Long
    Dim ErrorDescription As String
    Dim i As Long

    On Error GoTo ErrorHandler

    Set DBWSheet = RequiredWorksheet(ThisWorkbook, DBW_SHEET)
    LastRow = LastRowWithLineData(DBWSheet)

    If LastRow < FIRST_DATA_ROW Then
        MsgBox "No data rows are present.", vbInformation, Caption
        Exit Sub
    End If
    If LastRow > LAST_DATA_ROW Then LastRow = LAST_DATA_ROW

    ReDim CheckedRows(1 To LastRow)

    For CurrentRow = FIRST_DATA_ROW To LastRow
        If StrComp(ReadCellText(DBWSheet.Cells(CurrentRow, DISPOSITION_COLUMN)), _
                   DispositionValue, vbTextCompare) = 0 Then
            CheckedCount = CheckedCount + 1
            CheckedRows(CheckedCount) = CurrentRow
        End If
    Next CurrentRow

    If CheckedCount = 0 Then
        MsgBox "No rows are set to " & DispositionValue & " in the Status column.", vbInformation, Caption
        Exit Sub
    End If

    If AskReason Then
        ReasonResponse = Application.InputBox( _
            Prompt:="Enter the reason these " & CheckedCount & " row(s) are invalid.", _
            Title:="Invalid Line Item Reason", Type:=2)
        If VarType(ReasonResponse) = vbBoolean Then Exit Sub
        Reason = Trim$(CStr(ReasonResponse))
        If Len(Reason) = 0 Then
            MsgBox "An invalid reason is required.", vbExclamation, "Reason Required"
            Exit Sub
        End If
    End If

    If MsgBox("Move " & CheckedCount & " checked row(s) to " & ArchiveSheetName & "?", _
            vbQuestion + vbYesNo + vbDefaultButton2, "Confirm " & Caption) <> vbYes Then
        Exit Sub
    End If

    OriginalEvents = Application.EnableEvents
    OriginalScreenUpdating = Application.ScreenUpdating
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    'Reverse order so row deletions don't shift indices.
    For i = CheckedCount To 1 Step -1
        CurrentRow = CheckedRows(i)

        If StrComp(StatusValue, "CLEARED", vbTextCompare) = 0 And _
           Len(ReadCellText(DBWSheet.Cells(CurrentRow, COL_PROMO_ID))) = 0 Then
            SkippedMessages = SkippedMessages & "  Invoice " & _
                ReadCellText(DBWSheet.Cells(CurrentRow, COL_INVOICE)) & " / Item " & _
                ReadCellText(DBWSheet.Cells(CurrentRow, COL_ITEM_CODE)) & " (no Promo ID)" & vbCrLf
        Else
            SaveDBWRow DBWSheet, CurrentRow
            ArchiveDBWRow DBWSheet, CurrentRow, ArchiveSheetName, StatusValue, Reason
            UpdateSavedStatus ReadCellText(DBWSheet.Cells(CurrentRow, KEY_COLUMN)), StatusValue
            DBWSheet.Range( _
                DBWSheet.Cells(CurrentRow, FIRST_DATA_COLUMN), _
                DBWSheet.Cells(CurrentRow, SOURCE_ROW_COLUMN)).Delete Shift:=xlUp
            ProcessedCount = ProcessedCount + 1
        End If
    Next i

    Application.EnableEvents = OriginalEvents
    Application.ScreenUpdating = OriginalScreenUpdating

    RefreshAllDBWLineActions DBWSheet

    If ProcessedCount > 0 Then MsgBox ProcessedCount & " row(s) moved to " & ArchiveSheetName & ".", vbInformation, Caption
    If Len(SkippedMessages) > 0 Then
        MsgBox "Skipped (no Promo ID):" & vbCrLf & SkippedMessages, vbInformation, Caption
    End If

    Exit Sub

ErrorHandler:

    ErrorNumber = Err.Number
    ErrorDescription = Err.Description

    On Error Resume Next
    Application.EnableEvents = OriginalEvents
    Application.ScreenUpdating = OriginalScreenUpdating
    On Error GoTo 0

    MsgBox Caption & " could not be completed." & vbCrLf & vbCrLf & _
        "Error " & ErrorNumber & ": " & ErrorDescription, vbCritical, Caption & " Error"

End Sub

'=========================================================
' CREATE STORAGE SHEETS
'=========================================================
'No sheets are created in this workbook any more. Kept so existing calls still work.
Public Sub EnsureDBWStorageSheets()
End Sub

Private Function EnsureSavedDataSheet() As Worksheet

    Dim TargetSheet As Worksheet
    Dim ColumnNumber As Long

    'Never creates the sheet; returns Nothing when it does not exist.
    Set TargetSheet = FindWorksheet(ThisWorkbook, SAVED_SHEET)
    If TargetSheet Is Nothing Then Exit Function

    TargetSheet.Cells(1, SAVE_KEY).Value = "Record Key"
    TargetSheet.Cells(1, SAVE_STATUS).Value = "Status"
    TargetSheet.Cells(1, SAVE_UPDATED_AT).Value = "Updated At"
    TargetSheet.Cells(1, SAVE_UPDATED_BY).Value = "Updated By"

    For ColumnNumber = FIRST_DATA_COLUMN To LAST_SAVED_COLUMN
        TargetSheet.Cells(1, SAVE_DATA_START + ColumnNumber - 1).Value = _
            "DBW " & ColumnLetter(ColumnNumber)
    Next ColumnNumber

    TargetSheet.Cells(1, SAVE_DISPOSITION_COLUMN).Value = "Disposition"

    TargetSheet.Rows(1).Font.Bold = True
    TargetSheet.Visible = xlSheetVeryHidden

    Set EnsureSavedDataSheet = TargetSheet

End Function

Private Function EnsureArchiveSheet( _
    ByVal SheetName As String) As Worksheet

    Dim TargetSheet As Worksheet
    Dim DBWSheet As Worksheet

    'Never creates the sheet; returns Nothing when it does not exist.
    Set TargetSheet = FindWorksheet(ThisWorkbook, SheetName)
    If TargetSheet Is Nothing Then Exit Function

    Set DBWSheet = FindWorksheet(ThisWorkbook, DBW_SHEET)

    If StrComp(SheetName, READY_TO_CLEAR_SHEET, vbTextCompare) = 0 Then
        With TargetSheet
            .Cells(1, 1).Value = "Activityseq"
            .Cells(1, 2).Value = "Client"
            .Cells(1, 3).Value = "Client Sign On"
            .Cells(1, 4).Value = "Customer Name"
            .Cells(1, 5).Value = "Customer"
            .Cells(1, 6).Value = "Customer Sign On"
            .Cells(1, 7).Value = "Invoice Number"
            .Cells(1, 8).Value = "Receive Date"
            .Cells(1, 9).Value = "Entry Date"
            .Cells(1, 10).Value = "Deduction Date"
            .Cells(1, 11).Value = "Claim type"
            .Cells(1, 12).Value = "Client Reference Number"
            .Cells(1, 13).Value = "Claim Amount"
            .Cells(1, 14).Value = "DBW Group Name"
            .Cells(1, 15).Value = "Count Of DBW Groups For Claim Line"
            .Cells(1, 16).Value = "Performance Start Date"
            .Cells(1, 17).Value = "Performance End Date"
            .Cells(1, 18).Value = "Acosta Event #"
            .Cells(1, 19).Value = "Check Remit"
            .Cells(1, 20).Value = "Disposition"
            .Cells(1, 21).Value = "Processed At"
            .Cells(1, 22).Value = "Processed By"
            .Cells(1, 23).Value = "Record Key"

            With .Range("A1:W1")
                .Interior.Pattern = xlSolid
                .Interior.Color = RGB(13, 31, 61)
                .Font.Name = "Calibri"
                .Font.Size = 10
                .Font.Bold = True
                .Font.Color = RGB(255, 255, 255)
                .HorizontalAlignment = xlCenter
                .VerticalAlignment = xlCenter
            End With
            .Rows(1).RowHeight = 28
            .Rows(1).WrapText = True
        End With
    Else
        If Not DBWSheet Is Nothing Then
            TargetSheet.Range( _
                TargetSheet.Cells(1, FIRST_DATA_COLUMN), _
                TargetSheet.Cells(1, LAST_SAVED_COLUMN)).Value = _
            DBWSheet.Range( _
                DBWSheet.Cells(TABLE_HEADER_ROW, FIRST_DATA_COLUMN), _
                DBWSheet.Cells(TABLE_HEADER_ROW, LAST_SAVED_COLUMN)).Value
        End If

        TargetSheet.Cells(1, ARCHIVE_STATUS_COLUMN).Value = "Disposition"
        TargetSheet.Cells(1, ARCHIVE_REASON_COLUMN).Value = "Disposition Reason"
        TargetSheet.Cells(1, ARCHIVE_PROCESSED_AT_COLUMN).Value = "Processed At"
        TargetSheet.Cells(1, ARCHIVE_PROCESSED_BY_COLUMN).Value = "Processed By"
        TargetSheet.Cells(1, ARCHIVE_KEY_COLUMN).Value = "Record Key"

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
        Err.Raise vbObjectError + 1000, "LoadInvoiceLines", _
            "The DBW worksheet was not supplied."
    End If

    EnsureDBWStorageSheets

    RequestedInvoice = Trim$(RequestedInvoice)

    ClearInvoiceOutput DestinationSheet

    If Len(RequestedInvoice) = 0 Then Exit Sub

    Set SourceWorksheet = RequiredWorksheet(DestinationSheet.Parent, SOURCE_SHEET)
    Call RequiredWorksheet(DestinationSheet.Parent, LOOKUP_SHEET)

    HeaderRow = FindHeaderRow(SourceWorksheet)

    If HeaderRow = 0 Then
        Err.Raise vbObjectError + 1001, "LoadInvoiceLines", _
            "The Invoice Report header row was not found."
    End If

    InvoiceColumn = FindColumn(SourceWorksheet, HeaderRow, _
        Array("Invoice Reference", "Invoice Number", "Invoice #"))
    ContractColumn = FindColumn(SourceWorksheet, HeaderRow, _
        Array("Contract#", "Contract #", "Contract Number"))
    ItemUPCColumn = FindColumn(SourceWorksheet, HeaderRow, _
        Array("UPC", "Item UPC", "Item UPC Number"))
    ItemCodeColumn = FindColumn(SourceWorksheet, HeaderRow, _
        Array("Item Code"))
    DescriptionColumn = FindColumn(SourceWorksheet, HeaderRow, _
        Array("Item Description", "Product Description"))
    QuantityColumn = FindColumn(SourceWorksheet, HeaderRow, _
        Array("Quantity", "Qty"))
    RateColumn = FindColumn(SourceWorksheet, HeaderRow, _
        Array("Allowance Rate", "Per Unit Allowance Rate"))
    TotalColumn = FindColumn(SourceWorksheet, HeaderRow, _
        Array("Item Total Amount", "Total"))
    CaseUPCColumn = FindColumn(SourceWorksheet, HeaderRow, _
        Array("Case UPC"))
    PackColumn = FindColumn(SourceWorksheet, HeaderRow, _
        Array("Number of Packs", "Pack"))
    SizeColumn = FindColumn(SourceWorksheet, HeaderRow, _
        Array("Pack Size", "Size"))
    AllowanceColumn = FindColumn(SourceWorksheet, HeaderRow, _
        Array("Allowance Type"))

    'Optional.
    EventColumn = FindColumn(SourceWorksheet, HeaderRow, _
        Array("Acosta Event #", "Acosta Event Number", "Event #", "Event Number"))
    'Optional.
    PromoColumn = FindColumn(SourceWorksheet, HeaderRow, _
        Array("Promo ID", "PromoID", "Promotion ID", "PromotionID"))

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

    LastSourceRow = SourceWorksheet.Cells(SourceWorksheet.Rows.Count, InvoiceColumn).End(xlUp).Row

    Set Occurrences = CreateObject("Scripting.Dictionary")

    OutputRow = FIRST_DATA_ROW

    For SourceRow = HeaderRow + 1 To LastSourceRow

        If InvoiceMatches(ReadCellText(SourceWorksheet.Cells(SourceRow, InvoiceColumn)), _
                RequestedInvoice) Then

            FoundCount = FoundCount + 1

            ItemCode = ReadCellText(SourceWorksheet.Cells(SourceRow, ItemCodeColumn))

            BaseKey = NormalizeKeyPart(ReadCellText(DestinationSheet.Range("B2"))) & "|" & _
                      NormalizeKeyPart(RequestedInvoice) & "|" & _
                      NormalizeKeyPart(ItemCode)

            If Occurrences.Exists(BaseKey) Then
                OccurrenceNumber = CLng(Occurrences(BaseKey)) + 1
                Occurrences(BaseKey) = OccurrenceNumber
            Else
                OccurrenceNumber = 1
                Occurrences.Add BaseKey, OccurrenceNumber
            End If

            RecordKey = BaseKey & "|" & Format$(OccurrenceNumber, "0000")

            RecordStatus = vbNullString
            On Error Resume Next
            RecordStatus = GetSavedStatus(RecordKey)
            On Error GoTo 0

            If StrComp(RecordStatus, "CLEARED", vbTextCompare) <> 0 And _
               StrComp(RecordStatus, "READY TO CLEAR", vbTextCompare) <> 0 And _
               StrComp(RecordStatus, "INVALID", vbTextCompare) <> 0 And _
               StrComp(RecordStatus, "NON TRADE", vbTextCompare) <> 0 Then

                If OutputRow > LAST_DATA_ROW Then
                    Err.Raise vbObjectError + 1002, "LoadInvoiceLines", _
                        "The invoice has more lines than DBW can hold."
                End If

                WriteBaseInvoiceLine SourceWorksheet, SourceRow, DestinationSheet, OutputRow, _
                    RequestedInvoice, ContractColumn, ItemUPCColumn, ItemCodeColumn, _
                    DescriptionColumn, QuantityColumn, RateColumn, TotalColumn, CaseUPCColumn, _
                    PackColumn, SizeColumn, AllowanceColumn, _
                    EventColumn, PromoColumn

                On Error Resume Next
                DestinationSheet.Cells(OutputRow, KEY_COLUMN).NumberFormat = "@"
                DestinationSheet.Cells(OutputRow, KEY_COLUMN).Value = RecordKey
                DestinationSheet.Cells(OutputRow, SOURCE_ROW_COLUMN).Value = SourceRow
                On Error GoTo 0

                RefreshFixedInvoiceFields SourceWorksheet, SourceRow, DestinationSheet, OutputRow

                RestoreSavedDBWRow DestinationSheet, OutputRow, RecordKey

                EnsureDBWLookupFormulas DestinationSheet, OutputRow

                PopulateDBWLineActions DestinationSheet, OutputRow

                VisibleCount = VisibleCount + 1
                OutputRow = OutputRow + 1

            End If

        End If

    Next SourceRow

    If FoundCount = 0 Then
        Err.Raise vbObjectError + 1003, "LoadInvoiceLines", _
            "Invoice '" & RequestedInvoice & "' was not found in Invoice Report."
    End If

    DestinationSheet.Columns(KEY_COLUMN).Hidden = True
    DestinationSheet.Columns(SOURCE_ROW_COLUMN).Hidden = True

    Application.StatusBar = CStr(VisibleCount) & " active line(s) loaded."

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

End Sub

Public Sub RefreshAllFixedInvoiceFields()

    Dim DestinationSheet As Worksheet
    Dim SourceWorksheet As Worksheet
    Dim CurrentRow As Long
    Dim SourceRow As Long
    Dim LastDBWRow As Long

    Set DestinationSheet = RequiredWorksheet(ThisWorkbook, DBW_SHEET)
    Set SourceWorksheet = RequiredWorksheet(ThisWorkbook, SOURCE_SHEET)

    LastDBWRow = DestinationSheet.Cells(DestinationSheet.Rows.Count, COL_INVOICE).End(xlUp).Row

    For CurrentRow = FIRST_DATA_ROW To LastDBWRow
        SourceRow = CLng(Val(DestinationSheet.Cells(CurrentRow, SOURCE_ROW_COLUMN).Value2))

        If SourceRow >= 2 Then
            RefreshFixedInvoiceFields SourceWorksheet, SourceRow, DestinationSheet, CurrentRow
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
    ByVal EventColumn As Long, _
    ByVal PromoColumn As Long)

    Dim CaseUPC As String
    Dim ItemUPC As String

    DestinationSheet.Range( _
        DestinationSheet.Cells(OutputRow, FIRST_DATA_COLUMN), _
        DestinationSheet.Cells(OutputRow, SOURCE_ROW_COLUMN)).ClearContents

    WriteText DestinationSheet.Cells(OutputRow, COL_INVOICE), InvoiceNumber

    WriteText DestinationSheet.Cells(OutputRow, COL_ITEM_CODE), _
        ReadCellText(SourceWorksheet.Cells(SourceRow, ItemCodeColumn))

    CaseUPC = ExtractDigits(SourceWorksheet.Cells(SourceRow, CaseUPCColumn))
    If Len(CaseUPC) = 10 Then
        WriteText DestinationSheet.Cells(OutputRow, COL_CASE_UPC_10), CaseUPC
    ElseIf Len(CaseUPC) = 5 Then
        WriteText DestinationSheet.Cells(OutputRow, COL_CASE_UPC_5), CaseUPC
    End If

    ItemUPC = ExtractDigits(SourceWorksheet.Cells(SourceRow, ItemUPCColumn))
    If Len(ItemUPC) = 10 Then
        WriteText DestinationSheet.Cells(OutputRow, COL_ITEM_UPC_10), ItemUPC
    ElseIf Len(ItemUPC) = 5 Then
        WriteText DestinationSheet.Cells(OutputRow, COL_ITEM_UPC_5), ItemUPC
    End If

    CopyValue SourceWorksheet.Cells(SourceRow, DescriptionColumn), _
        DestinationSheet.Cells(OutputRow, COL_DESCRIPTION)
    CopyValue SourceWorksheet.Cells(SourceRow, PackColumn), _
        DestinationSheet.Cells(OutputRow, COL_PACK)
    CopyValue SourceWorksheet.Cells(SourceRow, SizeColumn), _
        DestinationSheet.Cells(OutputRow, COL_SIZE)
    CopyValue SourceWorksheet.Cells(SourceRow, RateColumn), _
        DestinationSheet.Cells(OutputRow, COL_RATE)
    CopyValue SourceWorksheet.Cells(SourceRow, QuantityColumn), _
        DestinationSheet.Cells(OutputRow, COL_QUANTITY)
    CopyValue SourceWorksheet.Cells(SourceRow, TotalColumn), _
        DestinationSheet.Cells(OutputRow, COL_TOTAL)
    CopyValue SourceWorksheet.Cells(SourceRow, AllowanceColumn), _
        DestinationSheet.Cells(OutputRow, COL_ALLOWANCE)

    WriteText DestinationSheet.Cells(OutputRow, COL_CONTRACT), _
        ReadCellText(SourceWorksheet.Cells(SourceRow, ContractColumn))

    If EventColumn > 0 Then
        WriteText DestinationSheet.Cells(OutputRow, COL_ACOSTA_EVENT), _
            ReadCellText(SourceWorksheet.Cells(SourceRow, EventColumn))
    End If

    If PromoColumn > 0 Then
        WriteText DestinationSheet.Cells(OutputRow, COL_PROMO_ID), _
            ReadCellText(SourceWorksheet.Cells(SourceRow, PromoColumn))
    End If

End Sub

'=========================================================
' SAVE ONE ACTIVE DBW ROW (includes the AC Disposition dropdown)
'=========================================================
Public Sub SaveDBWRow( _
    ByVal DestinationSheet As Worksheet, _
    ByVal DestinationRow As Long)

    Dim SavedSheet As Worksheet
    Dim RecordKey As String
    Dim SavedRow As Long

    If DestinationSheet Is Nothing Then Exit Sub

    If DestinationRow < FIRST_DATA_ROW Or DestinationRow > LAST_DATA_ROW Then Exit Sub

    If Not HasSaveableData(DestinationSheet, DestinationRow) Then Exit Sub

    RecordKey = ReadCellText(DestinationSheet.Cells(DestinationRow, KEY_COLUMN))

    'Rows typed in by hand have no key yet, so create one.
    If Len(RecordKey) = 0 Then
        RecordKey = BuildManualRecordKey(DestinationSheet, DestinationRow)
        DestinationSheet.Cells(DestinationRow, KEY_COLUMN).NumberFormat = "@"
        DestinationSheet.Cells(DestinationRow, KEY_COLUMN).Value = RecordKey
    End If

    Set SavedSheet = EnsureSavedDataSheet()
    If SavedSheet Is Nothing Then Exit Sub          'no saved-data sheet in this workbook

    SavedRow = FindSavedRow(SavedSheet, RecordKey)
    If SavedRow = 0 Then SavedRow = NextUsedRow(SavedSheet)

    SavedSheet.Cells(SavedRow, SAVE_KEY).NumberFormat = "@"
    SavedSheet.Cells(SavedRow, SAVE_KEY).Value = RecordKey
    SavedSheet.Cells(SavedRow, SAVE_STATUS).Value = "ACTIVE"
    SavedSheet.Cells(SavedRow, SAVE_UPDATED_AT).Value = Now
    SavedSheet.Cells(SavedRow, SAVE_UPDATED_AT).NumberFormat = "yyyy-mm-dd hh:mm:ss"
    SavedSheet.Cells(SavedRow, SAVE_UPDATED_BY).Value = CurrentUserName()

    SavedSheet.Cells(SavedRow, SAVE_DATA_START).Resize(1, LAST_SAVED_COLUMN).Value = _
        DestinationSheet.Cells(DestinationRow, FIRST_DATA_COLUMN).Resize(1, LAST_SAVED_COLUMN).Value

    'Keep the Disposition dropdown selection (AC) with the saved row.
    SavedSheet.Cells(SavedRow, SAVE_DISPOSITION_COLUMN).Value = _
        DestinationSheet.Cells(DestinationRow, DISPOSITION_COLUMN).Value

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
    If SavedSheet Is Nothing Then Exit Sub

    SavedRow = FindSavedRow(SavedSheet, RecordKey)
    If SavedRow = 0 Then Exit Sub

    On Error Resume Next
    SavedStatus = Trim$(CStr(SavedSheet.Cells(SavedRow, SAVE_STATUS).Value2))
    On Error GoTo 0

    If StrComp(SavedStatus, "ACTIVE", vbTextCompare) <> 0 Then Exit Sub

    DestinationSheet.Cells(DestinationRow, FIRST_DATA_COLUMN).Resize(1, LAST_SAVED_COLUMN).Value = _
        SavedSheet.Cells(SavedRow, SAVE_DATA_START).Resize(1, LAST_SAVED_COLUMN).Value

End Sub

'Re-applies the saved Disposition selection to a row, matched by Record Key.
Private Sub RestoreSavedDisposition( _
    ByVal DestinationSheet As Worksheet, _
    ByVal DestinationRow As Long)

    Dim SavedSheet As Worksheet
    Dim SavedRow As Long
    Dim RecordKey As String
    Dim SavedValue As String

    RecordKey = ReadCellText(DestinationSheet.Cells(DestinationRow, KEY_COLUMN))
    If Len(RecordKey) = 0 Then Exit Sub

    Set SavedSheet = FindWorksheet(ThisWorkbook, SAVED_SHEET)
    If SavedSheet Is Nothing Then Exit Sub

    SavedRow = FindSavedRow(SavedSheet, RecordKey)
    If SavedRow = 0 Then Exit Sub

    SavedValue = ReadCellText(SavedSheet.Cells(SavedRow, SAVE_DISPOSITION_COLUMN))
    If IsValidDisposition(SavedValue) Then
        DestinationSheet.Cells(DestinationRow, DISPOSITION_COLUMN).Value = NormalizeDisposition(SavedValue)
    End If

End Sub

'True when the text is one of the dropdown values (Ready to Clear Bot / Invalid / Non-Trade).
Private Function IsValidDisposition( _
    ByVal DispositionText As String) As Boolean

    IsValidDisposition = Len(NormalizeDisposition(DispositionText)) > 0

End Function

'Returns the dropdown spelling of a disposition, or "" when it is not one of the three values.
Private Function NormalizeDisposition( _
    ByVal DispositionText As String) As String

    DispositionText = Trim$(DispositionText)

    'Saved rows from before the rename hold the old "Clear" text.
    If StrComp(DispositionText, DISPOSITION_CLEAR, vbTextCompare) = 0 Or _
       StrComp(DispositionText, "Clear", vbTextCompare) = 0 Then
        NormalizeDisposition = DISPOSITION_CLEAR
    ElseIf StrComp(DispositionText, DISPOSITION_INVALID, vbTextCompare) = 0 Then
        NormalizeDisposition = DISPOSITION_INVALID
    ElseIf StrComp(DispositionText, DISPOSITION_NON_TRADE, vbTextCompare) = 0 Then
        NormalizeDisposition = DISPOSITION_NON_TRADE
    End If

End Function

'Adds the Ready to Clear Bot / Invalid / Non-Trade dropdown to the Disposition column (AC8:AC1000).
Public Sub ApplyDispositionValidation( _
    ByVal DBWSheet As Worksheet)

    If DBWSheet Is Nothing Then Exit Sub

    With DBWSheet.Range( _
            DBWSheet.Cells(FIRST_DATA_ROW, DISPOSITION_COLUMN), _
            DBWSheet.Cells(LAST_DATA_ROW, DISPOSITION_COLUMN))

        .NumberFormat = "@"
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter

        With .Validation
            .Delete
            .Add Type:=xlValidateList, _
                 AlertStyle:=xlValidAlertStop, _
                 Operator:=xlBetween, _
                 Formula1:=DISPOSITION_LIST
            .IgnoreBlank = True
            .InCellDropdown = True
            .ShowInput = False
            .ShowError = True
            .ErrorTitle = "Status"
            .ErrorMessage = "Choose Ready to Clear Bot, Invalid or Non-Trade from the list."
        End With

        'Color the Status cells by value (conditional formatting).
        .FormatConditions.Delete

        With .FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, _
                Formula1:="=""" & DISPOSITION_CLEAR & """")
            .Interior.Color = RGB(198, 239, 206)
            .Font.Color = RGB(0, 97, 0)
            .Font.Bold = True
        End With

        With .FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, _
                Formula1:="=""" & DISPOSITION_INVALID & """")
            .Interior.Color = RGB(255, 199, 206)
            .Font.Color = RGB(156, 0, 6)
            .Font.Bold = True
        End With

        With .FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, _
                Formula1:="=""" & DISPOSITION_NON_TRADE & """")
            .Interior.Color = RGB(255, 235, 156)
            .Font.Color = RGB(156, 87, 0)
            .Font.Bold = True
        End With

    End With

End Sub

Private Function GetSavedStatus( _
    ByVal RecordKey As String) As String

    Dim SavedSheet As Worksheet
    Dim SavedRow As Long

    Set SavedSheet = EnsureSavedDataSheet()
    If SavedSheet Is Nothing Then
        GetSavedStatus = "ACTIVE"
        Exit Function
    End If

    SavedRow = FindSavedRow(SavedSheet, RecordKey)

    If SavedRow = 0 Then
        GetSavedStatus = "ACTIVE"
    Else
        On Error Resume Next
        GetSavedStatus = Trim$(CStr(SavedSheet.Cells(SavedRow, SAVE_STATUS).Value2))
        On Error GoTo 0

        If Len(GetSavedStatus) = 0 Then GetSavedStatus = "ACTIVE"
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
' ACTION CELLS (Disposition dropdown in column AC)
'=========================================================
Public Sub PopulateDBWLineActions( _
    ByVal DestinationSheet As Worksheet, _
    ByVal DestinationRow As Long)

    Dim HasData As Boolean
    Dim KeepDisposition As String

    If DestinationSheet Is Nothing Then Exit Sub

    If DestinationRow < FIRST_DATA_ROW Or DestinationRow > LAST_DATA_ROW Then Exit Sub

    HasData = HasSaveableData(DestinationSheet, DestinationRow)

    'Remember the existing selection so editing a row does not wipe it.
    KeepDisposition = NormalizeDisposition( _
        ReadCellText(DestinationSheet.Cells(DestinationRow, DISPOSITION_COLUMN)))

    ClearActionCells DestinationSheet, DestinationRow

    If Not HasData Then Exit Sub

    'A row with data always has a working Status dropdown (even if AC was disabled).
    With DestinationSheet.Cells(DestinationRow, DISPOSITION_COLUMN).Validation
        .Delete
        .Add Type:=xlValidateList, _
             AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, _
             Formula1:=DISPOSITION_LIST
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowInput = False
        .ShowError = True
        .ErrorTitle = "Status"
        .ErrorMessage = "Choose Ready to Clear Bot, Invalid or Non-Trade from the list."
    End With

    If Len(KeepDisposition) > 0 Then
        DestinationSheet.Cells(DestinationRow, DISPOSITION_COLUMN).Value = KeepDisposition
    Else
        'Re-apply the selection stored in the saved data (matched by Record Key).
        RestoreSavedDisposition DestinationSheet, DestinationRow
    End If

End Sub

Public Sub RefreshAllDBWLineActions( _
    ByVal DestinationSheet As Worksheet)

    Dim CurrentRow As Long
    Dim LastPopulatedRow As Long

    If DestinationSheet Is Nothing Then Exit Sub

    With DestinationSheet.Range( _
            DestinationSheet.Cells(FIRST_DATA_ROW, DISPOSITION_COLUMN), _
            DestinationSheet.Cells(LAST_DATA_ROW, DISPOSITION_COLUMN))

        .ClearContents
        .Interior.Pattern = xlNone
        .Font.Bold = False
        .Font.ColorIndex = xlAutomatic

    End With

    LastPopulatedRow = LastRowWithLineData(DestinationSheet)

    If LastPopulatedRow >= FIRST_DATA_ROW Then

        If LastPopulatedRow > LAST_DATA_ROW Then LastPopulatedRow = LAST_DATA_ROW

        For CurrentRow = FIRST_DATA_ROW To LastPopulatedRow
            PopulateDBWLineActions DestinationSheet, CurrentRow
        Next CurrentRow

    End If

    'No invoice lines: disable the Status column (AC). Otherwise make sure it is enabled.
    If LastPopulatedRow < FIRST_DATA_ROW Then
        DisableDispositionColumn DestinationSheet
    Else
        ApplyDispositionValidation DestinationSheet
    End If

    DestinationSheet.Columns(KEY_COLUMN).Hidden = True
    DestinationSheet.Columns(SOURCE_ROW_COLUMN).Hidden = True

End Sub

'Enables the Status column (AC) when the sheet has line data, disables it when it has none.
Public Sub SyncDispositionColumnState( _
    ByVal DBWSheet As Worksheet)

    If DBWSheet Is Nothing Then Exit Sub

    If LastRowWithLineData(DBWSheet) < FIRST_DATA_ROW Then
        DisableDispositionColumn DBWSheet
    Else
        ApplyDispositionValidation DBWSheet
    End If

End Sub

'Called from the DBW sheet's Worksheet_Change. Clears anything pasted or typed into the Status
'column (AC) that is not one of the three dropdown values, or that sits on a row with no invoice
'line data (validation does not stop pasted values).
Public Sub EnforceStatusEntries( _
    ByVal DBWSheet As Worksheet, _
    ByVal Target As Range)

    Dim StatusCells As Range
    Dim StatusCell As Range
    Dim StatusText As String

    If DBWSheet Is Nothing Then Exit Sub
    If Target Is Nothing Then Exit Sub

    Set StatusCells = Application.Intersect(Target, DBWSheet.Range( _
        DBWSheet.Cells(FIRST_DATA_ROW, DISPOSITION_COLUMN), _
        DBWSheet.Cells(LAST_DATA_ROW, DISPOSITION_COLUMN)))
    If StatusCells Is Nothing Then Exit Sub

    For Each StatusCell In StatusCells.Cells
        StatusText = Trim$(ReadCellText(StatusCell))
        If Len(StatusText) > 0 Then
            If Not HasSaveableData(DBWSheet, StatusCell.Row) Or _
               (StrComp(StatusText, DISPOSITION_CLEAR, vbTextCompare) <> 0 And _
                StrComp(StatusText, DISPOSITION_INVALID, vbTextCompare) <> 0 And _
                StrComp(StatusText, DISPOSITION_NON_TRADE, vbTextCompare) <> 0) Then
                StatusCell.ClearContents
            End If
        End If
    Next StatusCell

End Sub

'Disables the Status column (AC8:AC1000): greys it out and rejects any entry / removes the dropdown.
Private Sub DisableDispositionColumn( _
    ByVal DBWSheet As Worksheet)

    If DBWSheet Is Nothing Then Exit Sub

    With DBWSheet.Range( _
            DBWSheet.Cells(FIRST_DATA_ROW, DISPOSITION_COLUMN), _
            DBWSheet.Cells(LAST_DATA_ROW, DISPOSITION_COLUMN))

        .ClearContents
        .FormatConditions.Delete
        .Interior.Pattern = xlSolid
        .Interior.Color = RGB(217, 217, 217)

        With .Validation
            .Delete
            .Add Type:=xlValidateCustom, _
                 AlertStyle:=xlValidAlertStop, _
                 Formula1:="=FALSE"
            .IgnoreBlank = True
            .ShowInput = False
            .ShowError = True
            .ErrorTitle = "Status disabled"
            .ErrorMessage = "The Status column is disabled until invoice lines are loaded."
        End With

    End With

End Sub

Private Sub ClearActionCells( _
    ByVal DestinationSheet As Worksheet, _
    ByVal DestinationRow As Long)

    With DestinationSheet.Cells(DestinationRow, DISPOSITION_COLUMN)

        .ClearContents
        .Interior.Pattern = xlNone
        .Font.Name = "Calibri"
        .Font.Size = 9
        .Font.Bold = False
        .Font.ColorIndex = xlAutomatic

    End With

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

    LastRow = LastRowWithLineData(DBWSheet)
    If LastRow > LAST_DATA_ROW Then LastRow = LAST_DATA_ROW

    For CurrentRow = FIRST_DATA_ROW To LastRow
        If HasSaveableData(DBWSheet, CurrentRow) Then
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
    If ArchiveSheet Is Nothing Then
        Err.Raise vbObjectError + 1202, "ArchiveDBWRow", _
            "The '" & ArchiveSheetName & "' sheet does not exist. No sheets are created in the DBW workbook."
    End If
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

        Dim EventNum As String
        Dim GroupCount As Long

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
            End If
        End If

        '1. Activityseq
        If DisputeRow > 0 And Col_Activityseq > 0 Then
            WriteText ArchiveSheet.Cells(ArchiveRow, 1), ReadCellText(LookupSheet.Cells(DisputeRow, Col_Activityseq))
        Else
            WriteText ArchiveSheet.Cells(ArchiveRow, 1), ActivitySeq
        End If

        '2. Client (CustomerCode)
        If DisputeRow > 0 And Col_CustomerCode > 0 Then
            WriteText ArchiveSheet.Cells(ArchiveRow, 2), ReadCellText(LookupSheet.Cells(DisputeRow, Col_CustomerCode))
        End If

        '3. Client Sign On
        ArchiveSheet.Cells(ArchiveRow, 3).Value = DestinationSheet.Cells(SelectedRow, COL_CLIENT).Value

        '4. Customer Name
        If DisputeRow > 0 And Col_ClientCustomer > 0 Then
            WriteText ArchiveSheet.Cells(ArchiveRow, 4), ReadCellText(LookupSheet.Cells(DisputeRow, Col_ClientCustomer))
        End If

        '5. Customer
        If DisputeRow > 0 And Col_ClientCustomerCode > 0 Then
            WriteText ArchiveSheet.Cells(ArchiveRow, 5), ReadCellText(LookupSheet.Cells(DisputeRow, Col_ClientCustomerCode))
        End If

        '6. Customer Sign On
        ArchiveSheet.Cells(ArchiveRow, 6).Value = DestinationSheet.Cells(SelectedRow, COL_CUSTOMER).Value

        '7. Invoice Number
        ArchiveSheet.Cells(ArchiveRow, 7).NumberFormat = "@"
        ArchiveSheet.Cells(ArchiveRow, 7).Value = DestinationSheet.Cells(SelectedRow, COL_INVOICE).Value

        '8. Receive Date / 9. Entry Date
        If DisputeRow > 0 And Col_ActivityDate > 0 Then
            CopyDate LookupSheet.Cells(DisputeRow, Col_ActivityDate), ArchiveSheet.Cells(ArchiveRow, 8)
            CopyDate LookupSheet.Cells(DisputeRow, Col_ActivityDate), ArchiveSheet.Cells(ArchiveRow, 9)
        End If

        '10. Deduction Date
        If DisputeRow > 0 And Col_DeductionDate > 0 Then
            CopyDate LookupSheet.Cells(DisputeRow, Col_DeductionDate), ArchiveSheet.Cells(ArchiveRow, 10)
        End If

        '11. Claim type
        If DisputeRow > 0 And Col_PromotionType > 0 Then
            WriteText ArchiveSheet.Cells(ArchiveRow, 11), ReadCellText(LookupSheet.Cells(DisputeRow, Col_PromotionType))
        Else
            WriteText ArchiveSheet.Cells(ArchiveRow, 11), ReadCellText(DestinationSheet.Range("E3"))
        End If

        '12. Client Reference Number
        If DisputeRow > 0 And Col_ClientDeductionRef > 0 Then
            WriteText ArchiveSheet.Cells(ArchiveRow, 12), ReadCellText(LookupSheet.Cells(DisputeRow, Col_ClientDeductionRef))
        Else
            WriteText ArchiveSheet.Cells(ArchiveRow, 12), ReadCellText(DestinationSheet.Range("B4"))
        End If

        '13. Claim Amount
        CopyValue DestinationSheet.Cells(SelectedRow, COL_TOTAL), ArchiveSheet.Cells(ArchiveRow, 13)
        ArchiveSheet.Cells(ArchiveRow, 13).NumberFormat = "#,##0.00"

        EventNum = ReadCellText(DestinationSheet.Cells(SelectedRow, COL_ACOSTA_EVENT))
        GroupCount = CountDBWGroupsForEvent(DestinationSheet, EventNum)

        '14. DBW Group Name / 15. Count Of DBW Groups
        ArchiveSheet.Cells(ArchiveRow, 14).Value = DestinationSheet.Cells(SelectedRow, COL_DBW_GROUP).Value
        ArchiveSheet.Cells(ArchiveRow, 15).Value = GroupCount

        '16. / 17. Performance dates
        CopyDate DestinationSheet.Cells(SelectedRow, COL_CONTRACT_START_DATE), ArchiveSheet.Cells(ArchiveRow, 16)
        CopyDate DestinationSheet.Cells(SelectedRow, COL_CONTRACT_END_DATE), ArchiveSheet.Cells(ArchiveRow, 17)

        '18. Acosta Event # (19. Check Remit is left blank: the DBW Check Remit column was removed)
        ArchiveSheet.Cells(ArchiveRow, 18).Value = DestinationSheet.Cells(SelectedRow, COL_ACOSTA_EVENT).Value

        '20. Disposition / 21. Processed At / 22. Processed By
        ArchiveSheet.Cells(ArchiveRow, 20).Value = StatusValue
        ArchiveSheet.Cells(ArchiveRow, 21).Value = Now
        ArchiveSheet.Cells(ArchiveRow, 21).NumberFormat = "yyyy-mm-dd hh:mm:ss"
        ArchiveSheet.Cells(ArchiveRow, 22).Value = CurrentUserName()

        '23. Record Key
        ArchiveSheet.Cells(ArchiveRow, 23).NumberFormat = "@"
        ArchiveSheet.Cells(ArchiveRow, 23).Value = _
            ReadCellText(DestinationSheet.Cells(SelectedRow, KEY_COLUMN))

        With ArchiveSheet.Range(ArchiveSheet.Cells(ArchiveRow, 1), ArchiveSheet.Cells(ArchiveRow, 23))
            .Font.Name = "Calibri"
            .Font.Size = 9
            .Interior.Pattern = xlSolid
            If ArchiveRow Mod 2 = 0 Then
                .Interior.Color = RGB(255, 255, 255)
            Else
                .Interior.Color = RGB(221, 235, 247)
            End If
        End With

        If StrComp(CStr(ArchiveSheet.Cells(ArchiveRow, 20).Value2), StatusValue, vbTextCompare) <> 0 Then
            Err.Raise vbObjectError + 1201, "ArchiveDBWRow", "The archive record could not be verified."
        End If
    Else
        'Copy the DBW row values in the same A:AB order (values only, so no clipboard is needed).
        ArchiveSheet.Range( _
            ArchiveSheet.Cells(ArchiveRow, FIRST_DATA_COLUMN), _
            ArchiveSheet.Cells(ArchiveRow, LAST_SAVED_COLUMN)).Value = _
        DestinationSheet.Range( _
            DestinationSheet.Cells(SelectedRow, FIRST_DATA_COLUMN), _
            DestinationSheet.Cells(SelectedRow, LAST_SAVED_COLUMN)).Value

        ArchiveSheet.Cells(ArchiveRow, ARCHIVE_STATUS_COLUMN).Value = StatusValue
        ArchiveSheet.Cells(ArchiveRow, ARCHIVE_REASON_COLUMN).Value = Reason
        ArchiveSheet.Cells(ArchiveRow, ARCHIVE_PROCESSED_AT_COLUMN).Value = Now
        ArchiveSheet.Cells(ArchiveRow, ARCHIVE_PROCESSED_AT_COLUMN).NumberFormat = "yyyy-mm-dd hh:mm:ss"
        ArchiveSheet.Cells(ArchiveRow, ARCHIVE_PROCESSED_BY_COLUMN).Value = CurrentUserName()
        ArchiveSheet.Cells(ArchiveRow, ARCHIVE_KEY_COLUMN).NumberFormat = "@"
        ArchiveSheet.Cells(ArchiveRow, ARCHIVE_KEY_COLUMN).Value = _
            ReadCellText(DestinationSheet.Cells(SelectedRow, KEY_COLUMN))

        If StrComp(CStr(ArchiveSheet.Cells(ArchiveRow, ARCHIVE_STATUS_COLUMN).Value2), StatusValue, vbTextCompare) <> 0 Then
            Err.Raise vbObjectError + 1201, "ArchiveDBWRow", "The archive record could not be verified."
        End If
    End If

End Sub

Private Sub UpdateSavedStatus( _
    ByVal RecordKey As String, _
    ByVal NewStatus As String)

    Dim SavedSheet As Worksheet
    Dim SavedRow As Long

    If Len(RecordKey) = 0 Then Exit Sub

    Set SavedSheet = EnsureSavedDataSheet()
    If SavedSheet Is Nothing Then Exit Sub

    SavedRow = FindSavedRow(SavedSheet, RecordKey)
    If SavedRow = 0 Then Exit Sub

    SavedSheet.Cells(SavedRow, SAVE_STATUS).Value = NewStatus
    SavedSheet.Cells(SavedRow, SAVE_UPDATED_AT).Value = Now
    SavedSheet.Cells(SavedRow, SAVE_UPDATED_BY).Value = CurrentUserName()

End Sub

'=========================================================
' DELETE VISIBLE DBW LINE ONLY
'=========================================================
Public Sub DeleteSelectedDBWLine()

    Dim DestinationSheet As Worksheet
    Dim SelectedRow As Long
    Dim OriginalEvents As Boolean
    Dim OriginalScreenUpdating As Boolean

    On Error GoTo ErrorHandler

    Set DestinationSheet = RequiredWorksheet(ThisWorkbook, DBW_SHEET)

    If Not ActiveSheet Is DestinationSheet Then
        MsgBox "Select a line on DBW first.", vbExclamation, "Select DBW Line"
        Exit Sub
    End If

    SelectedRow = ActiveCell.Row

    If SelectedRow < FIRST_DATA_ROW Or SelectedRow > LAST_DATA_ROW Then
        MsgBox "Select a populated DBW line.", vbExclamation, "Invalid Selection"
        Exit Sub
    End If

    If Len(ReadCellText(DestinationSheet.Cells(SelectedRow, COL_INVOICE))) = 0 Then Exit Sub

    If MsgBox("Delete this visible DBW line?" & vbCrLf & vbCrLf & _
            "The saved record and Invoice Report will not be changed.", _
            vbQuestion + vbYesNo + vbDefaultButton2, "Delete Visible Line") <> vbYes Then Exit Sub

    OriginalEvents = Application.EnableEvents
    OriginalScreenUpdating = Application.ScreenUpdating

    Application.EnableEvents = False
    Application.ScreenUpdating = False

    DestinationSheet.Range( _
        DestinationSheet.Cells(SelectedRow, FIRST_DATA_COLUMN), _
        DestinationSheet.Cells(SelectedRow, SOURCE_ROW_COLUMN)).Delete Shift:=xlUp

    Application.EnableEvents = OriginalEvents
    Application.ScreenUpdating = OriginalScreenUpdating

    RefreshAllDBWLineActions DestinationSheet
    Exit Sub

ErrorHandler:

    Application.EnableEvents = True
    Application.ScreenUpdating = True

    MsgBox "The visible DBW line could not be deleted." & vbCrLf & vbCrLf & _
        "Error " & Err.Number & ": " & Err.Description, vbCritical, "Delete Error"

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

    Set SourceSheet = RequiredWorksheet(ThisWorkbook, DBW_SHEET)

    ActivitySequence = ReadCellText(SourceSheet.Range("B2"))
    InvoiceReference = ReadCellText(SourceSheet.Range("B3"))

    If Len(ActivitySequence) > 0 Then
        SuggestedName = "DBW Activity " & SafeFileName(ActivitySequence) & ".xlsm"
    ElseIf Len(InvoiceReference) > 0 Then
        SuggestedName = "DBW " & SafeFileName(InvoiceReference) & ".xlsm"
    Else
        SuggestedName = "DBW Portable Copy.xlsm"
    End If

    SavePath = Application.GetSaveAsFilename( _
        InitialFileName:=SuggestedName, _
        FileFilter:="Excel Macro-Enabled Workbook (*.xlsm), *.xlsm", _
        Title:="Save a Self-Contained DBW File")

    If VarType(SavePath) = vbBoolean Then
        If SavePath = False Then Exit Sub
    End If

    If LCase$(Right$(CStr(SavePath), 5)) <> ".xlsm" Then
        SavePath = CStr(SavePath) & ".xlsm"
    End If

    If StrComp(CStr(SavePath), ThisWorkbook.FullName, vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 1600, "GenerateSeparateDBWFile", _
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
        MsgBox "A self-contained DBW file was created:" & vbCrLf & vbCrLf & _
            CStr(SavePath) & vbCrLf & vbCrLf & _
            "The copy includes its VBA and saved history. It does not require OneDrive.", _
            vbInformation, "Portable DBW File Created"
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

    MsgBox "The portable DBW file could not be created." & vbCrLf & vbCrLf & _
        "Error " & ErrorNumber & ": " & ErrorDescription, vbCritical, "Portable File Error"

End Sub

Private Sub SaveDBWHistorySilent( _
    ByVal DBWSheet As Worksheet)

    If DBWSheet Is Nothing Then Exit Sub

    WriteHeaderHistory DBWSheet, ReadCellText(DBWSheet.Range("B3"))
    SaveAllDBWRows DBWSheet

End Sub

'=========================================================
' CLIENT AND CUSTOMER SIGN ON USING ACTIVITY SEQUENCE
'=========================================================
Public Sub EnsureDBWLookupFormulas( _
    ByVal DestinationSheet As Worksheet, _
    ByVal DestinationRow As Long)

    Dim ClientSignOn As String
    Dim CustomerSignOn As String

    If DestinationSheet Is Nothing Then Exit Sub

    If DestinationRow < FIRST_DATA_ROW Or DestinationRow > LAST_DATA_ROW Then Exit Sub

    If GetActivitySignOnValues(DestinationSheet, ClientSignOn, CustomerSignOn) Then
        WriteText DestinationSheet.Cells(DestinationRow, COL_CLIENT), ClientSignOn
        WriteText DestinationSheet.Cells(DestinationRow, COL_CUSTOMER), CustomerSignOn
    Else
        DestinationSheet.Cells(DestinationRow, COL_CLIENT).ClearContents
        DestinationSheet.Cells(DestinationRow, COL_CUSTOMER).ClearContents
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
    If DestinationRow < FIRST_DATA_ROW Or DestinationRow > LAST_DATA_ROW Then Exit Sub

    PopulatePPGPromoFamily DestinationSheet, DestinationRow

End Sub

Private Sub PopulatePPGPromoFamily( _
    ByVal DestinationSheet As Worksheet, _
    ByVal DestinationRow As Long)

    Dim LookupSheet As Worksheet
    Dim PromoFamilyResult As String
    Dim DBWGroupResult As String
    Dim LookupKey As String
    Dim MatchRow As Long

    If DestinationSheet Is Nothing Then Exit Sub

    Set LookupSheet = RequiredWorksheet(DestinationSheet.Parent, PPG_SHEET)

    '1) Case UPC: 10-digit first, then 5-digit.
    LookupKey = NormalizeLookupText(DestinationSheet.Cells(DestinationRow, COL_CASE_UPC_10).Value2)
    If IsValidUPC(LookupKey) Then
        If TryGetPPGValue(LookupSheet, PPG_COL_CASE_UPC, LookupKey, PromoFamilyResult, DBWGroupResult, MatchRow) Then
            ApplyPPGMatch DestinationSheet, DestinationRow, LookupSheet, MatchRow, PromoFamilyResult, DBWGroupResult
            Exit Sub
        End If
    End If

    LookupKey = NormalizeLookupText(DestinationSheet.Cells(DestinationRow, COL_CASE_UPC_5).Value2)
    If IsValidUPC(LookupKey) Then
        If TryGetPPGValue(LookupSheet, PPG_COL_CASE_UPC, LookupKey, PromoFamilyResult, DBWGroupResult, MatchRow) Then
            ApplyPPGMatch DestinationSheet, DestinationRow, LookupSheet, MatchRow, PromoFamilyResult, DBWGroupResult
            Exit Sub
        End If
    End If

    '2) Item Code.
    LookupKey = NormalizeLookupText(DestinationSheet.Cells(DestinationRow, COL_ITEM_CODE).Value2)
    If Len(LookupKey) > 0 Then
        If TryGetPPGValue(LookupSheet, PPG_COL_ITEM_CODE, LookupKey, PromoFamilyResult, DBWGroupResult, MatchRow) Then
            ApplyPPGMatch DestinationSheet, DestinationRow, LookupSheet, MatchRow, PromoFamilyResult, DBWGroupResult
            Exit Sub
        End If
    End If

    '3) Item UPC: 10-digit first, then 5-digit.
    LookupKey = NormalizeLookupText(DestinationSheet.Cells(DestinationRow, COL_ITEM_UPC_10).Value2)
    If IsValidUPC(LookupKey) Then
        If TryGetPPGValue(LookupSheet, PPG_COL_ITEM_UPC, LookupKey, PromoFamilyResult, DBWGroupResult, MatchRow) Then
            ApplyPPGMatch DestinationSheet, DestinationRow, LookupSheet, MatchRow, PromoFamilyResult, DBWGroupResult
            Exit Sub
        End If
    End If

    LookupKey = NormalizeLookupText(DestinationSheet.Cells(DestinationRow, COL_ITEM_UPC_5).Value2)
    If IsValidUPC(LookupKey) Then
        If TryGetPPGValue(LookupSheet, PPG_COL_ITEM_UPC, LookupKey, PromoFamilyResult, DBWGroupResult, MatchRow) Then
            ApplyPPGMatch DestinationSheet, DestinationRow, LookupSheet, MatchRow, PromoFamilyResult, DBWGroupResult
            Exit Sub
        End If
    End If

    '4) No match.
    WriteText DestinationSheet.Cells(DestinationRow, COL_PPG_PROMO_FAMILY), PPG_NO_MATCH_VALUE
    WriteText DestinationSheet.Cells(DestinationRow, COL_DBW_GROUP), PPG_NO_MATCH_VALUE
End Sub

'Writes the PPG/Promo Family and DBW Group, then fills any blank Item Code,
'Case UPC and Item UPC cells from the same PPG row. Existing entries are kept.
Private Sub ApplyPPGMatch( _
    ByVal DestinationSheet As Worksheet, _
    ByVal DestinationRow As Long, _
    ByVal LookupSheet As Worksheet, _
    ByVal MatchRow As Long, _
    ByVal PromoFamilyResult As String, _
    ByVal DBWGroupResult As String)

    Dim PPGValue As String

    WriteText DestinationSheet.Cells(DestinationRow, COL_PPG_PROMO_FAMILY), PromoFamilyResult
    WriteText DestinationSheet.Cells(DestinationRow, COL_DBW_GROUP), DBWGroupResult

    If MatchRow < PPG_FIRST_DATA_ROW Then Exit Sub

    PPGValue = ReadCellText(LookupSheet.Cells(MatchRow, PPG_COL_ITEM_CODE))
    FillIfBlank DestinationSheet.Cells(DestinationRow, COL_ITEM_CODE), PPGValue

    PPGValue = ExtractDigits(LookupSheet.Cells(MatchRow, PPG_COL_CASE_UPC))
    If Len(PPGValue) = 10 Then
        FillIfBlank DestinationSheet.Cells(DestinationRow, COL_CASE_UPC_10), PPGValue
    ElseIf Len(PPGValue) = 5 Then
        FillIfBlank DestinationSheet.Cells(DestinationRow, COL_CASE_UPC_5), PPGValue
    End If

    PPGValue = ExtractDigits(LookupSheet.Cells(MatchRow, PPG_COL_ITEM_UPC))
    If Len(PPGValue) = 10 Then
        FillIfBlank DestinationSheet.Cells(DestinationRow, COL_ITEM_UPC_10), PPGValue
    ElseIf Len(PPGValue) = 5 Then
        FillIfBlank DestinationSheet.Cells(DestinationRow, COL_ITEM_UPC_5), PPGValue
    End If
End Sub

Private Sub FillIfBlank( _
    ByVal DestinationCell As Range, _
    ByVal TextValue As String)

    If Len(TextValue) = 0 Then Exit Sub
    If Len(ReadCellText(DestinationCell)) > 0 Then Exit Sub

    WriteText DestinationCell, TextValue
End Sub

Private Function TryGetPPGValue( _
    ByVal LookupSheet As Worksheet, _
    ByVal LookupColumn As Long, _
    ByVal LookupKey As String, _
    ByRef PromoFamilyResult As String, _
    ByRef DBWGroupResult As String, _
    ByRef MatchRow As Long) As Boolean

    Dim LastLookupRow As Long
    Dim LookupValues As Variant
    Dim PromoFamilyValues As Variant
    Dim DBWGroupValues As Variant
    Dim RowIndex As Long
    Dim CandidateKey As String

    PromoFamilyResult = vbNullString
    DBWGroupResult = vbNullString
    MatchRow = 0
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
            MatchRow = PPG_FIRST_DATA_ROW
            TryGetPPGValue = True
        End If
        Exit Function
    End If

    For RowIndex = 1 To UBound(LookupValues, 1)
        CandidateKey = NormalizeLookupText(LookupValues(RowIndex, 1))
        If StrComp(CandidateKey, LookupKey, vbTextCompare) = 0 Then
            PromoFamilyResult = SafeVariantText(PromoFamilyValues(RowIndex, 1))
            DBWGroupResult = SafeVariantText(DBWGroupValues(RowIndex, 1))
            MatchRow = PPG_FIRST_DATA_ROW + RowIndex - 1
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
        On Error Resume Next
        NormalizeLookupText = Trim$(CStr(SourceValue))
        On Error GoTo 0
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
    Dim NormalizedActivity As String
    Dim ActivityColumn As Long
    Dim ClientSignOnColumn As Long
    Dim CustomerSignOnColumn As Long
    Dim LastLookupRow As Long
    Dim SourceData As Variant
    Dim SourceIndex As Long
    Dim RowActivityText As String

    If DestinationSheet Is Nothing Then Exit Function

    NormalizedActivity = NormalizeKeyPart(ReadCellText(DestinationSheet.Range("B2")))

    If Len(NormalizedActivity) = 0 Then
        CachedActivity = vbNullString
        CachedClientSignOn = vbNullString
        CachedCustomerSignOn = vbNullString
        CachedFound = False
        Exit Function
    End If

    If StrComp(CachedActivity, NormalizedActivity, vbBinaryCompare) = 0 Then
        ClientSignOn = CachedClientSignOn
        CustomerSignOn = CachedCustomerSignOn
        GetActivitySignOnValues = CachedFound
        Exit Function
    End If

    CachedActivity = NormalizedActivity
    CachedClientSignOn = vbNullString
    CachedCustomerSignOn = vbNullString
    CachedFound = False

    Set LookupSheet = RequiredWorksheet(DestinationSheet.Parent, LOOKUP_SHEET)

    ActivityColumn = FindColumn(LookupSheet, 1, _
        Array("Activityseq", "Activity Seq", "Activity Sequence"))
    ClientSignOnColumn = FindColumn(LookupSheet, 1, _
        Array("CustomerCode", "Customer Code"))
    CustomerSignOnColumn = FindColumn(LookupSheet, 1, _
        Array("ClientCustomerCode", "Client Customer Code"))

    RequireColumn ActivityColumn, "Activityseq"
    RequireColumn ClientSignOnColumn, "CustomerCode"
    RequireColumn CustomerSignOnColumn, "ClientCustomerCode"

    LastLookupRow = LookupSheet.Cells(LookupSheet.Rows.Count, ActivityColumn).End(xlUp).Row

    If LastLookupRow < 2 Then Exit Function

    SourceData = LookupSheet.Range( _
        LookupSheet.Cells(2, 1), _
        LookupSheet.Cells(LastLookupRow, _
            Application.Max(ActivityColumn, ClientSignOnColumn, CustomerSignOnColumn))).Value2

    For SourceIndex = 1 To UBound(SourceData, 1)

        RowActivityText = vbNullString
        On Error Resume Next
        RowActivityText = CStr(SourceData(SourceIndex, ActivityColumn))
        On Error GoTo 0

        If StrComp(NormalizeKeyPart(RowActivityText), NormalizedActivity, vbTextCompare) = 0 Then
            CachedClientSignOn = SafeVariantText(SourceData(SourceIndex, ClientSignOnColumn))
            CachedCustomerSignOn = SafeVariantText(SourceData(SourceIndex, CustomerSignOnColumn))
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
        On Error Resume Next
        SafeVariantText = Trim$(CStr(SourceValue))
        On Error GoTo 0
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

    LastPopulatedRow = DestinationSheet.Cells(DestinationSheet.Rows.Count, COL_INVOICE).End(xlUp).Row

    If LastPopulatedRow < FIRST_DATA_ROW Then Exit Sub
    If LastPopulatedRow > LAST_DATA_ROW Then LastPopulatedRow = LAST_DATA_ROW

    RowCount = LastPopulatedRow - FIRST_DATA_ROW + 1

    ReDim ClientValues(1 To RowCount, 1 To 1)
    ReDim CustomerValues(1 To RowCount, 1 To 1)

    If GetActivitySignOnValues(DestinationSheet, ClientSignOn, CustomerSignOn) Then
        For RowIndex = 1 To RowCount
            ClientValues(RowIndex, 1) = ClientSignOn
            CustomerValues(RowIndex, 1) = CustomerSignOn
        Next RowIndex
    End If

    DestinationSheet.Cells(FIRST_DATA_ROW, COL_CLIENT).Resize(RowCount, 1).NumberFormat = "@"
    DestinationSheet.Cells(FIRST_DATA_ROW, COL_CUSTOMER).Resize(RowCount, 1).NumberFormat = "@"
    DestinationSheet.Cells(FIRST_DATA_ROW, COL_CLIENT).Resize(RowCount, 1).Value = ClientValues
    DestinationSheet.Cells(FIRST_DATA_ROW, COL_CUSTOMER).Resize(RowCount, 1).Value = CustomerValues

End Sub

'=========================================================
' CLEAR DBW OUTPUT
'=========================================================
Public Sub ClearInvoiceOutput( _
    ByVal DestinationSheet As Worksheet)

    If DestinationSheet Is Nothing Then Exit Sub

    DestinationSheet.Range( _
        DestinationSheet.Cells(FIRST_DATA_ROW, FIRST_DATA_COLUMN), _
        DestinationSheet.Cells(LAST_DATA_ROW, SOURCE_ROW_COLUMN)).ClearContents

    With DestinationSheet.Range( _
            DestinationSheet.Cells(FIRST_DATA_ROW, DISPOSITION_COLUMN), _
            DestinationSheet.Cells(LAST_DATA_ROW, DISPOSITION_COLUMN))

        .Interior.Pattern = xlNone
        .Font.Bold = False
        .Font.ColorIndex = xlAutomatic

    End With

    'The output is empty now, so the Status column (AC) is disabled until lines load again.
    DisableDispositionColumn DestinationSheet

    DestinationSheet.Columns(KEY_COLUMN).Hidden = True
    DestinationSheet.Columns(SOURCE_ROW_COLUMN).Hidden = True

End Sub

'=========================================================
' SAVE FILE IN R1 (holds only the DBW History sheet)
'=========================================================
'Resolves R1 to a full data file path (.xlsx). R1 may hold a folder or a full path
'ending in .xlsx (a path ending in .xlsm is switched to .xlsx).
Private Function ResolveSaveFilePath( _
    ByVal DBWSheet As Worksheet) As String

    Const DEFAULT_FILE_NAME As String = "DBW Save File.xlsx"
    Dim TargetPath As String
    Dim FullPath As String

    TargetPath = ReadCellText(DBWSheet.Range("R1"))
    If Len(TargetPath) = 0 Then Exit Function

    If LCase$(Right$(TargetPath, 5)) = ".xlsx" Then
        FullPath = TargetPath
    ElseIf LCase$(Right$(TargetPath, 5)) = ".xlsm" Then
        FullPath = Left$(TargetPath, Len(TargetPath) - 5) & ".xlsx"
    Else
        If Right$(TargetPath, 1) = "\" Then TargetPath = Left$(TargetPath, Len(TargetPath) - 1)
        FullPath = TargetPath & "\" & DEFAULT_FILE_NAME
    End If

    ResolveSaveFilePath = FullPath

End Function

'=========================================================
' SOURCE HEADER HELPERS
'=========================================================
Private Function FindHeaderRow( _
    ByVal SourceWorksheet As Worksheet) As Long

    Dim RowNumber As Long

    For RowNumber = 1 To MAX_HEADER_ROW

        If FindColumn(SourceWorksheet, RowNumber, _
                Array("Invoice Reference", "Invoice Number", "Invoice #")) > 0 Then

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

        CurrentHeader = NormalizeHeader(HeaderCellText(SourceWorksheet.Cells(HeaderRow, CurrentColumn)))

        For Each HeaderAlias In HeaderAliases

            If StrComp(CurrentHeader, NormalizeHeader(CStr(HeaderAlias)), vbTextCompare) = 0 Then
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
        Err.Raise vbObjectError + 1300, "RequireColumn", _
            "Required header not found: " & HeaderName
    End If

End Sub

Private Function HeaderCellText( _
    ByVal HeaderCell As Range) As String

    Dim HeaderValue As Variant

    If HeaderCell.MergeCells Then
        HeaderValue = HeaderCell.MergeArea.Cells(1, 1).Value2
    Else
        HeaderValue = HeaderCell.Value2
    End If

    If IsError(HeaderValue) Or IsEmpty(HeaderValue) Then
        HeaderCellText = vbNullString
    Else
        On Error Resume Next
        HeaderCellText = CStr(HeaderValue)
        On Error GoTo 0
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

    Set RequiredWorksheet = FindWorksheet(ParentWorkbook, WorksheetName)

    If RequiredWorksheet Is Nothing Then
        Err.Raise vbObjectError + 1301, "RequiredWorksheet", _
            "Worksheet not found: " & WorksheetName
    End If

End Function

Private Function FindWorksheet( _
    ByVal ParentWorkbook As Workbook, _
    ByVal WorksheetName As String) As Worksheet

    If ParentWorkbook Is Nothing Then Exit Function

    On Error Resume Next
    Set FindWorksheet = ParentWorkbook.Worksheets(WorksheetName)
    On Error GoTo 0

End Function

'=========================================================
' GENERAL VALUE HELPERS
'=========================================================
Private Sub CopyValue( _
    ByVal SourceCell As Range, _
    ByVal DestinationCell As Range)

    If IsError(SourceCell.Value) Or IsEmpty(SourceCell.Value) Then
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

    If IsError(CellValue) Or IsEmpty(CellValue) Or IsNull(CellValue) Then Exit Function

    On Error Resume Next
    DisplayValue = Trim$(SourceCell.Text)
    On Error GoTo 0

    If Len(DisplayValue) = 0 Or _
            InStr(1, DisplayValue, "#") > 0 Or _
            InStr(1, DisplayValue, "E+", vbTextCompare) > 0 Then

        If IsNumeric(CellValue) Then
            DisplayValue = Format$(CellValue, "0")
        Else
            On Error Resume Next
            DisplayValue = Trim$(CStr(CellValue))
            On Error GoTo 0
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
        CurrentCharacter = Mid$(SourceText, CharacterNumber, 1)
        If CurrentCharacter >= "0" And CurrentCharacter <= "9" Then
            Result = Result & CurrentCharacter
        End If
    Next CharacterNumber

    ExtractDigits = Result

End Function

'Builds a unique record key (Activity|Invoice|Item|0001) for a row with no key.
Private Function BuildManualRecordKey( _
    ByVal TargetSheet As Worksheet, _
    ByVal TargetRow As Long) As String

    Dim Identifier As String
    Dim BaseKey As String
    Dim ScanRow As Long
    Dim Occurrence As Long
    Dim ExistingKey As String

    Identifier = ReadCellText(TargetSheet.Cells(TargetRow, COL_ITEM_CODE))
    If Len(Identifier) = 0 Then Identifier = ReadCellText(TargetSheet.Cells(TargetRow, COL_CASE_UPC_10))
    If Len(Identifier) = 0 Then Identifier = ReadCellText(TargetSheet.Cells(TargetRow, COL_CASE_UPC_5))
    If Len(Identifier) = 0 Then Identifier = ReadCellText(TargetSheet.Cells(TargetRow, COL_ITEM_UPC_10))
    If Len(Identifier) = 0 Then Identifier = ReadCellText(TargetSheet.Cells(TargetRow, COL_ITEM_UPC_5))

    BaseKey = NormalizeKeyPart(ReadCellText(TargetSheet.Range("B2"))) & "|" & _
              NormalizeKeyPart(ReadCellText(TargetSheet.Cells(TargetRow, COL_INVOICE))) & "|" & _
              NormalizeKeyPart(Identifier)

    Occurrence = 1
    For ScanRow = FIRST_DATA_ROW To LAST_DATA_ROW
        If ScanRow <> TargetRow Then
            ExistingKey = ReadCellText(TargetSheet.Cells(ScanRow, KEY_COLUMN))
            If Left$(ExistingKey, Len(BaseKey) + 1) = BaseKey & "|" Then
                Occurrence = Occurrence + 1
            End If
        End If
    Next ScanRow

    BuildManualRecordKey = BaseKey & "|" & Format$(Occurrence, "0000")

End Function

'Last row holding an invoice number, item code or any UPC (columns C:H).
Private Function LastRowWithLineData( _
    ByVal TargetSheet As Worksheet) As Long

    Dim ColumnNumber As Long
    Dim ColumnLastRow As Long

    For ColumnNumber = COL_INVOICE To COL_ITEM_UPC_5
        ColumnLastRow = TargetSheet.Cells(TargetSheet.Rows.Count, ColumnNumber).End(xlUp).Row
        If ColumnLastRow > LastRowWithLineData Then
            LastRowWithLineData = ColumnLastRow
        End If
    Next ColumnNumber

End Function

'A row can be saved when it has an invoice number or any item code / UPC.
Private Function HasSaveableData( _
    ByVal TargetSheet As Worksheet, _
    ByVal TargetRow As Long) As Boolean

    HasSaveableData = _
        Len(ReadCellText(TargetSheet.Cells(TargetRow, COL_INVOICE))) > 0 Or _
        Len(ReadCellText(TargetSheet.Cells(TargetRow, COL_ITEM_CODE))) > 0 Or _
        Len(ReadCellText(TargetSheet.Cells(TargetRow, COL_CASE_UPC_10))) > 0 Or _
        Len(ReadCellText(TargetSheet.Cells(TargetRow, COL_CASE_UPC_5))) > 0 Or _
        Len(ReadCellText(TargetSheet.Cells(TargetRow, COL_ITEM_UPC_10))) > 0 Or _
        Len(ReadCellText(TargetSheet.Cells(TargetRow, COL_ITEM_UPC_5))) > 0

End Function

Private Function InvoiceMatches( _
    ByVal FirstValue As String, _
    ByVal SecondValue As String) As Boolean

    InvoiceMatches = _
        (StrComp(NormalizeKeyPart(FirstValue), NormalizeKeyPart(SecondValue), vbTextCompare) = 0)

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

    ColumnLetter = Split(ThisWorkbook.Worksheets(1).Cells(1, ColumnNumber).Address(False, False), "1")(0)

End Function

Private Function SafeFileName( _
    ByVal FileNameText As String) As String

    Dim InvalidCharacters As Variant
    Dim CharacterValue As Variant
    Dim Result As String

    Result = Trim$(FileNameText)

    InvalidCharacters = Array("\", "/", ":", "*", "?", """", "<", ">", "|")

    For Each CharacterValue In InvalidCharacters
        Result = Replace(Result, CStr(CharacterValue), "_")
    Next CharacterValue

    If Len(Result) = 0 Then Result = "DBW Export"

    SafeFileName = Result

End Function

'=========================================================
' EMERGENCY RESET / REBUILD
'=========================================================
'Force a full dashboard rebuild (run via Alt+F8). Note: this clears the saved data sheet.
Public Sub RebuildDBWDashboard()
    SetupDBWToolDashboard True
End Sub

Public Sub ResetExcelApplicationSettings()

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.StatusBar = False

    MsgBox "Excel settings were restored.", vbInformation, "Excel Settings Restored"

End Sub
    

