Attribute VB_Name = "Sheet1"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Option Explicit

'=========================================================
' PASTE THIS INTO THE "DBW" SHEET MODULE
' (VBA editor > double-click the DBW sheet under Microsoft Excel Objects)
'=========================================================

Private Const ACTIVITY_CELL_ADDRESS As String = "B2"
Private Const INVOICE_CELL_ADDRESS As String = "B3"
Private Const FIRST_DATA_ROW As Long = 8
Private Const LAST_DATA_ROW As Long = 1000

Private Const LAST_AUTOSAVE_COLUMN As String = "AC"   'AB = last data column, AC = Status dropdown

Private IsBusy As Boolean
Private PreviousInvoice As String
Private PreviousActivity As String

'=========================================================
' WORKSHEET ACTIVATE
'=========================================================
Private Sub Worksheet_Activate()

    On Error Resume Next

    Application.EnableEvents = True
    IsBusy = False

    PreviousActivity = CurrentActivityValue()
    PreviousInvoice = CurrentInvoiceValue()

    If StrComp(Trim$(CStr(Me.Range("A2").Value2)), "ACTIVITY SEQ#", vbTextCompare) <> 0 Then
        EnsureDBWStorageSheets
        SetupDBWToolDashboard False
    End If

    'Disable the Status column (AC) when no invoice lines are loaded.
    SyncDispositionColumnState Me

    Application.EnableEvents = True
    IsBusy = False
    On Error GoTo 0

End Sub

'Utility macro to re-enable Excel if events were disabled after a debug break
Public Sub EnableExcelEvents()
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    IsBusy = False
End Sub

'=========================================================
' WORKSHEET CHANGE
'=========================================================
Private Sub Worksheet_Change(ByVal Target As Range)

    If IsBusy Then Exit Sub

    Dim ActivityArea As Range
    Dim InvoiceArea As Range
    Dim ChangedData As Range
    Dim CurrentArea As Range
    Dim CurrentRow As Long


    Set ActivityArea = ActivitySelectionArea()
    If Not Application.Intersect(Target, ActivityArea) Is Nothing Then
        ProcessActivitySelection
        Exit Sub
    End If

    Set InvoiceArea = InvoiceSelectionArea()
    If Not Application.Intersect(Target, InvoiceArea) Is Nothing Or _
       Not Application.Intersect(Target, Me.Range(INVOICE_CELL_ADDRESS)) Is Nothing Then
        PreviousInvoice = vbNullString
        ProcessInvoiceSelection
        Exit Sub
    End If

    'Auto-save edits made in data columns A:AC (AC = Status dropdown)
    Set ChangedData = Application.Intersect(Target, Me.Range("A8:" & LAST_AUTOSAVE_COLUMN & "1000"))
    If ChangedData Is Nothing Then Exit Sub

    IsBusy = True
    Application.EnableEvents = False

    On Error Resume Next

    'Status (AC) only accepts Ready to Clear Bot / Invalid / Non-Trade, and only on rows with line data.
    EnforceStatusEntries Me, ChangedData

    For Each CurrentArea In ChangedData.Areas
        For CurrentRow = CurrentArea.Row To CurrentArea.Row + CurrentArea.Rows.Count - 1
            'Undo any formatting brought in by copy/paste.
            RestoreDataRowFormat Me.Range( _
                Me.Cells(CurrentRow, CurrentArea.Column), _
                Me.Cells(CurrentRow, CurrentArea.Column + CurrentArea.Columns.Count - 1)), CurrentRow
            If Not Application.Intersect(Target, Me.Range("D" & CurrentRow & ":H" & CurrentRow)) Is Nothing Then
                If Len(SafeText(Me.Cells(CurrentRow, 4))) > 0 Or _
                   Len(SafeText(Me.Cells(CurrentRow, 5))) > 0 Or _
                   Len(SafeText(Me.Cells(CurrentRow, 6))) > 0 Or _
                   Len(SafeText(Me.Cells(CurrentRow, 7))) > 0 Or _
                   Len(SafeText(Me.Cells(CurrentRow, 8))) > 0 Then
                    EnsureDBWLookupFormulas Me, CurrentRow
                End If
            End If
            If Len(SafeText(Me.Cells(CurrentRow, 3))) > 0 Or _
               Len(SafeText(Me.Cells(CurrentRow, 4))) > 0 Or _
               Len(SafeText(Me.Cells(CurrentRow, 5))) > 0 Or _
               Len(SafeText(Me.Cells(CurrentRow, 6))) > 0 Or _
               Len(SafeText(Me.Cells(CurrentRow, 7))) > 0 Or _
               Len(SafeText(Me.Cells(CurrentRow, 8))) > 0 Then
                SaveDBWRow Me, CurrentRow
                PopulateDBWLineActions Me, CurrentRow
            End If
        Next CurrentRow
    Next CurrentArea

    Application.EnableEvents = True
    IsBusy = False
    On Error GoTo 0

End Sub

'=========================================================
' PROCESS ACTIVITY SELECTION
'=========================================================
Private Sub ProcessActivitySelection()

    If IsBusy Then Exit Sub

    Dim ActivitySeq As String
    Dim InvoiceRef As String

    IsBusy = True
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    On Error Resume Next

    ActivitySeq = CurrentActivityValue()
    PreviousActivity = ActivitySeq

    If Len(ActivitySeq) = 0 Then
        Me.Range("B3,B4,E2,E3").ClearContents
        PreviousInvoice = vbNullString
        ClearInvoiceOutput Me
    Else
        InvoiceRef = PopulateDBWHeaderFromActivity(Me, ActivitySeq)
    End If

    Application.ScreenUpdating = True
    Application.EnableEvents = True
    IsBusy = False
    On Error GoTo 0

    If Len(InvoiceRef) > 0 Then
        ProcessInvoiceSelection
    End If

End Sub

'=========================================================
' PROCESS INVOICE SELECTION
'=========================================================
Private Sub ProcessInvoiceSelection()

    If IsBusy Then Exit Sub

    Dim InvoiceNumber As String

    IsBusy = True
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    On Error Resume Next

    InvoiceNumber = CurrentInvoiceValue()
    PreviousInvoice = InvoiceNumber

    If Len(InvoiceNumber) = 0 Then
        ClearInvoiceOutput Me
        Me.Range("B4,E2,E3").ClearContents
    Else
        ClearInvoiceOutput Me
        LoadInvoiceLines Me, InvoiceNumber
        RestoreDBWHeaderHistory Me, InvoiceNumber
        RefreshDBWSignOnValues Me
    End If

    RefreshAllDBWLineActions Me

    Application.ScreenUpdating = True
    Application.EnableEvents = True
    IsBusy = False
    On Error GoTo 0

End Sub
 '=========================================================
' SEARCH BUTTON ENTRY POINT (called by SearchDBW in the standard module)
' Runs the same search as typing in B2 / B3.
'=========================================================
Public Sub RunSearch()

    If Len(CurrentActivityValue()) > 0 Then
        ProcessActivitySelection
    ElseIf Len(CurrentInvoiceValue()) > 0 Then
        PreviousInvoice = vbNullString
        ProcessInvoiceSelection
    Else
        MsgBox "Enter an Activity Seq# in B2 or an Invoice Reference in B3, then click SEARCH.", _
            vbInformation, "Search"
        Exit Sub
    End If

    'The search routines swallow errors, so report a lookup that found nothing.
    If Len(CurrentActivityValue()) > 0 And Len(CurrentInvoiceValue()) = 0 Then
        MsgBox "Activity Seq# '" & CurrentActivityValue() & "' was not found in Dispute Summary Report.", _
            vbExclamation, "Search"
    ElseIf Len(SafeText(Me.Cells(FIRST_DATA_ROW, 3))) = 0 And _
           Len(SafeText(Me.Cells(FIRST_DATA_ROW, 4))) = 0 Then
        MsgBox "No line items were loaded for Invoice Reference '" & CurrentInvoiceValue() & "'.", _
            vbExclamation, "Search"
    End If

End Sub



'=========================================================
' CLEAR BUTTON ENTRY POINT (called by ClearDBW in the standard module)
' Empties B2, B3, B4, E2, E3 and the loaded lines; the Status column is disabled again.
'=========================================================
Public Sub RunClear()

    If IsBusy Then Exit Sub

    IsBusy = True
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    On Error Resume Next

    ActivitySelectionArea().ClearContents
    InvoiceSelectionArea().ClearContents
    Me.Range("B4,E2,E3").ClearContents
    PreviousActivity = vbNullString
    PreviousInvoice = vbNullString
    ClearInvoiceOutput Me

    Application.ScreenUpdating = True
    Application.EnableEvents = True
    IsBusy = False
    On Error GoTo 0

End Sub

'=========================================================
' HELPER FUNCTIONS
'=========================================================
Private Function ActivitySelectionArea() As Range
    Dim Cell As Range
    Set Cell = Me.Range(ACTIVITY_CELL_ADDRESS)
    If Cell.MergeCells Then
        Set ActivitySelectionArea = Cell.MergeArea
    Else
        Set ActivitySelectionArea = Cell
    End If
End Function

Private Function CurrentActivityValue() As String
    CurrentActivityValue = SafeText(ActivitySelectionArea().Cells(1, 1))
End Function

Private Function InvoiceSelectionArea() As Range
    Dim Cell As Range
    Set Cell = Me.Range(INVOICE_CELL_ADDRESS)
    If Cell.MergeCells Then
        Set InvoiceSelectionArea = Cell.MergeArea
    Else
        Set InvoiceSelectionArea = Cell
    End If
End Function

Private Function CurrentInvoiceValue() As String
    CurrentInvoiceValue = SafeText(InvoiceSelectionArea().Cells(1, 1))
End Function

'Re-applies the standard DBW data row look (matches SetupDBWToolDashboard)
'so pasted cells keep the template's fill and font.
Private Sub RestoreDataRowFormat(ByVal RowRange As Range, ByVal RowNumber As Long)
    With RowRange
        .Interior.Pattern = xlSolid
        If RowNumber Mod 2 = 0 Then
            .Interior.Color = RGB(255, 255, 255)
        Else
            .Interior.Color = RGB(221, 235, 247)
        End If
        .Font.Name = "Calibri"
        .Font.Size = 9
        .Font.Bold = False
        .Font.Italic = False
        .Font.Color = RGB(30, 30, 30)
    End With
End Sub

Private Function SafeText(ByVal SourceCell As Range) As String
    If SourceCell Is Nothing Then Exit Function
    On Error Resume Next
    Dim Val As Variant
    Val = SourceCell.Value
    If Not IsError(Val) And Not IsEmpty(Val) And Not IsNull(Val) Then
        SafeText = Trim$(CStr(Val))
    End If
    On Error GoTo 0
End Function


