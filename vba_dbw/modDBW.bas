Attribute VB_Name = "modDBW"
Option Explicit

'=========================================================
' ACOSTA DBW GENERATOR VALIDATION TOOL
' Buttons: CLEAR, REFRESH, SEARCH, IMPORT RAW DATA, GENERATE DBW
'=========================================================

Private Const DASH_SHEET As String = "Dashboard"
Private Const CF_SHEET As String = "Contract Feeds RAW"
Private Const PPG_SHEET As String = "PPG RAW"
Private Const APL_SHEET As String = "APL RAW"
Private Const TEMPLATE_FILE As String = "Proposed New DBWTemplate_11.20.2026.xlsx"

Public Const FIRST_ROW As Long = 17
Public Const LAST_ROW As Long = 2016
Private Const TOTAL_ROW As Long = 16
Private Const NOTE_CELL As String = "B14"

'Dashboard table columns
Public Const cClient As Long = 1
Public Const cCustomer As Long = 2
Public Const cCase As Long = 3
Public Const cItem As Long = 4
Public Const cStore As Long = 5
Public Const cAcosta As Long = 6
Public Const cCustEvt As Long = 7
Public Const cClientEvt As Long = 8
Public Const cClaimLine As Long = 9
Public Const cUnits As Long = 10
Public Const cRate1 As Long = 11
Public Const cRate2 As Long = 12
Public Const cRate3 As Long = 13
Public Const cAdmin As Long = 14
Public Const cStart As Long = 15
Public Const cEnd As Long = 16
Public Const cPromo As Long = 17
Public Const cTotal As Long = 18
Public Const cDesc As Long = 19
Public Const cPack As Long = 20
Public Const cPGrp As Long = 21
Public Const cDBWGrp As Long = 22

Private Const DATE_TOLERANCE_DAYS As Long = 14
Private Const RATE_TOLERANCE As Double = 0.005

'Lookup indexes (rebuilt on every public entry point)
Private dPpg As Object      'UCase(Product) -> Array(desc, packedSize, pack, pGroup, dbwGroup, itemCode)
Private dItem As Object     'UCase(itemCode) -> first Product
Private dItemCnt As Object  'UCase(itemCode) -> number of products sharing the item code
Private dApl As Object      'UCase(Product) -> Customer Prod. Code 1
Private mNotes As String
Private gTestMode As Boolean
Private gTestSubGroup As Boolean
Private gLastMsg As String

'=========================================================
' SMALL HELPERS
'=========================================================
Private Function Txt(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    Txt = Trim$(CStr(v))
End Function

Private Function SheetByName(ByVal nm As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If StrComp(ws.Name, nm, vbTextCompare) = 0 Then
            Set SheetByName = ws
            Exit Function
        End If
    Next ws
End Function

Private Function HeaderCol(ByVal ws As Worksheet, ByVal nm As String) As Long
    Dim v As Variant, c As Long
    v = ws.Range(ws.Cells(1, 1), ws.Cells(1, 100)).Value2
    For c = 1 To 100
        If StrComp(Txt(v(1, c)), nm, vbTextCompare) = 0 Then
            HeaderCol = c
            Exit Function
        End If
    Next c
End Function

Private Function NeedCol(ByVal ws As Worksheet, ByVal nm As String) As Long
    NeedCol = HeaderCol(ws, nm)
    If NeedCol = 0 Then
        Err.Raise vbObjectError + 2001, "modDBW", _
            "Column '" & nm & "' was not found in row 1 of sheet '" & ws.Name & "'." & vbCrLf & _
            "Use IMPORT RAW DATA to load the correct report."
    End If
End Function

Private Function LastRowOf(ByVal ws As Worksheet, ByVal col As Long) As Long
    'Last non-empty row of a column. Find is used because End(xlUp) stops at the first gap when the bottom cell is filled
    Dim f As Range
    Set f = ws.Columns(col).Find(What:="*", LookIn:=xlFormulas, LookAt:=xlPart, _
            SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If f Is Nothing Then LastRowOf = 1 Else LastRowOf = f.Row
End Function

Private Function ToSerial(ByVal v As Variant) As Double
    'Returns 0 when the value is not a usable date
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbString Then
        If Len(Trim$(CStr(v))) = 0 Then Exit Function
        If IsDate(v) Then ToSerial = CDbl(CDate(v))
    ElseIf IsNumeric(v) Then
        ToSerial = CDbl(v)
    ElseIf IsDate(v) Then
        ToSerial = CDbl(CDate(v))
    End If
End Function

Private Function ItemFromUpc(ByVal upc As String) As String
    'Last 5 digits of the Item UPC, plus the trailing letter(s) if the UPC ends with a letter
    Dim s As String, p As Long, core As String, tail As String
    s = UCase$(Trim$(upc))
    If Len(s) = 0 Then Exit Function
    p = Len(s)
    Do While p > 0
        If Mid$(s, p, 1) Like "[A-Z]" Then
            p = p - 1
        Else
            Exit Do
        End If
    Loop
    core = Left$(s, p)
    tail = Mid$(s, p + 1)
    If Len(core) = 0 Then Exit Function
    If Len(core) > 5 Then core = Right$(core, 5)
    ItemFromUpc = core & tail
End Function

Private Sub SetBusy(ByVal busy As Boolean)
    Application.EnableEvents = Not busy
    Application.ScreenUpdating = Not busy
End Sub
'Self-test hooks: in test mode (automation only) message boxes are answered automatically.

Public Sub SetTestMode(ByVal onOff As Boolean, Optional ByVal subGroup As Boolean = False)
    gTestMode = onOff
    gTestSubGroup = subGroup
    gLastMsg = ""
End Sub

Public Function LastMessage() As String
    LastMessage = gLastMsg
End Function

Private Function Ask(ByVal msg As String, Optional ByVal btn As VbMsgBoxStyle = vbOKOnly, Optional ByVal ttl As String = "") As VbMsgBoxResult
    If gTestMode Then
        gLastMsg = gLastMsg & "[" & ttl & "] " & msg & vbLf
        If InStr(ttl, "Sub-grouping") > 0 Then
            If gTestSubGroup Then Ask = vbYes Else Ask = vbNo
        Else
            Ask = vbYes
        End If
    Else
        Ask = MsgBox(msg, btn, ttl)
    End If
End Function

'=========================================================
' LOOKUP INDEXES (PPG RAW / APL RAW)
'=========================================================
Private Sub BuildIndexes()
    Dim ws As Worksheet, v As Variant, r As Long, last As Long
    Dim cProd As Long, cDsc As Long, cPkSz As Long, cPk As Long, cPG As Long, cUpc As Long, cDG As Long
    Dim key As String, ic As String

    Set dPpg = CreateObject("Scripting.Dictionary")
    Set dItem = CreateObject("Scripting.Dictionary")
    Set dItemCnt = CreateObject("Scripting.Dictionary")
    Set dApl = CreateObject("Scripting.Dictionary")

    Set ws = SheetByName(PPG_SHEET)
    If ws Is Nothing Then Err.Raise vbObjectError + 2002, "modDBW", "Sheet '" & PPG_SHEET & "' was not found."
    cProd = NeedCol(ws, "Product")
    cDsc = NeedCol(ws, "Description")
    cPkSz = NeedCol(ws, "Packed Size")
    cPk = NeedCol(ws, "Pack")
    cPG = NeedCol(ws, "P-Group Description")
    cUpc = NeedCol(ws, "Item UPC")
    cDG = NeedCol(ws, "DBW-Group Description")
    last = LastRowOf(ws, cProd)
    If last >= 2 Then
        v = ws.Range(ws.Cells(1, 1), ws.Cells(last + 1, 100)).Value2
        For r = 2 To last
            key = CodeKey(Txt(v(r, cProd)))
            If Len(key) > 0 Then
                ic = ItemFromUpc(Txt(v(r, cUpc)))
                If Not dPpg.Exists(key) Then
                    dPpg.Add key, Array(Txt(v(r, cDsc)), Txt(v(r, cPkSz)), Txt(v(r, cPk)), _
                                        Txt(v(r, cPG)), Txt(v(r, cDG)), ic)
                    If Len(ic) > 0 Then
                        If Not dItem.Exists(UCase$(ic)) Then
                            dItem.Add UCase$(ic), Txt(v(r, cProd))
                            dItemCnt.Add UCase$(ic), 1
                        Else
                            dItemCnt(UCase$(ic)) = dItemCnt(UCase$(ic)) + 1
                        End If
                    End If
                End If
            End If
        Next r
    End If

    Set ws = SheetByName(APL_SHEET)
    If ws Is Nothing Then Err.Raise vbObjectError + 2003, "modDBW", "Sheet '" & APL_SHEET & "' was not found."
    cProd = NeedCol(ws, "Product")
    cDsc = NeedCol(ws, "Customer Prod. Code 1")
    last = LastRowOf(ws, cProd)
    If last >= 2 Then
        v = ws.Range(ws.Cells(1, 1), ws.Cells(last + 1, 100)).Value2
        For r = 2 To last
            key = CodeKey(Txt(v(r, cProd)))
            If Len(key) > 0 Then
                If Not dApl.Exists(key) Then dApl.Add key, StoreCode(Txt(v(r, cDsc)))
            End If
        Next r
    End If
End Sub

Private Function StoreCode(ByVal s As String) As String
    'Numeric APL codes are shown as 7 digits with leading zeros (e.g. 158592 -> 0158592), as in the DBW template
    If Len(s) > 0 And Len(s) < 7 Then
        If s Like String$(Len(s), "#") Then s = String$(7 - Len(s), "0") & s
    End If
    StoreCode = s
End Function

Private Function CaseForItem(ByVal itemCode As String, ByRef sharedCount As Long) As String
    Dim k As String
    k = UCase$(Trim$(itemCode))
    If dItem.Exists(k) Then
        CaseForItem = dItem(k)
        sharedCount = dItemCnt(k)
    End If
End Function

Private Function ItemForCase(ByVal caseCode As String) As String
    Dim k As String, a As Variant
    k = CodeKey(caseCode)
    If dPpg.Exists(k) Then
        a = dPpg(k)
        ItemForCase = a(5)
    End If
End Function

Private Function PackOf(ByVal packedSize As String, ByVal packCount As String) As String
    PackOf = packCount
End Function

Private Function SizeOf(ByVal packedSize As String) As String
    Dim p As Long
    p = InStr(packedSize, "/")
    If p > 0 Then SizeOf = Trim$(Mid$(packedSize, p + 1)) Else SizeOf = packedSize
End Function

Private Sub ResolveCaseItem(ByRef caseV As String, ByRef itemV As String, ByVal itemDrives As Boolean)
    'Case <-> Item through the PPG report. The field the user edited drives the other one.
    Dim c2 As String, i2 As String, cnt As Long
    If (itemDrives Or Len(caseV) = 0) And Len(itemV) > 0 Then
        c2 = CaseForItem(itemV, cnt)
        If Len(c2) > 0 Then
            caseV = c2
            If cnt > 1 Then
                mNotes = mNotes & "Item " & itemV & " is shared by " & cnt & " cases; Case " & c2 & " was used. "
            End If
        End If
    ElseIf Len(caseV) > 0 Then
        i2 = ItemForCase(caseV)
        If Len(i2) > 0 Then itemV = i2
    End If
End Sub

Private Sub PutText(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long, ByVal s As String)
    If Txt(ws.Cells(r, c).Value2) <> s Then
        If Len(s) = 0 Then
            ws.Cells(r, c).ClearContents
        Else
            If ws.Cells(r, c).NumberFormat <> "@" Then ws.Cells(r, c).NumberFormat = "@"
            ws.Cells(r, c).Value2 = s
        End If
    End If
End Sub

Private Sub ClearRowLookups(ByVal ws As Worksheet, ByVal r As Long)
    ws.Cells(r, cClient).ClearContents
    ws.Cells(r, cCustomer).ClearContents
    ws.Cells(r, cStore).ClearContents
    ws.Range(ws.Cells(r, cDesc), ws.Cells(r, cDBWGrp)).ClearContents
End Sub

Private Sub SetNote(ByVal ws As Worksheet, ByVal msg As String)
    ws.Range(NOTE_CELL).Value2 = "Note: " & Trim$(msg)
End Sub

Private Function LastDataRow(ByVal ws As Worksheet) As Long
    Dim a As Long, b As Long
    a = ws.Cells(ws.Rows.Count, cCase).End(xlUp).Row
    b = ws.Cells(ws.Rows.Count, cItem).End(xlUp).Row
    If b > a Then a = b
    If a > LAST_ROW Then a = LAST_ROW
    LastDataRow = a
End Function

'=========================================================
' PER-LINE LOOKUPS (Case / Item / Store Code / PPG fields)
' editedCol = cCase or cItem when the user typed in that column, 0 for a full refresh.
'=========================================================
Public Function LookupRows(ByVal ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long, _
                           ByVal editedCol As Long) As Boolean
    Dim r As Long, caseV As String, itemV As String, info As Variant, store As String
    Dim clientTxt As String, custTxt As String

    On Error GoTo EH
    BuildIndexes
    mNotes = ""
    clientTxt = Txt(ws.Range("L3").Value2)
    custTxt = Txt(ws.Range("L4").Value2)

    For r = r1 To r2
        caseV = Txt(ws.Cells(r, cCase).Value2)
        itemV = Txt(ws.Cells(r, cItem).Value2)
        If Len(caseV) = 0 And Len(itemV) = 0 Then
            ClearRowLookups ws, r
        Else
            ResolveCaseItem caseV, itemV, (editedCol = cItem)
            PutText ws, r, cCase, caseV
            PutText ws, r, cItem, itemV
            PutText ws, r, cClient, clientTxt
            PutText ws, r, cCustomer, custTxt

            If Len(caseV) > 0 And dPpg.Exists(CodeKey(caseV)) Then
                info = dPpg(CodeKey(caseV))
                PutText ws, r, cDesc, CStr(info(0))
                PutText ws, r, cPack, CStr(info(1))
                PutText ws, r, cPGrp, CStr(info(3))
                PutText ws, r, cDBWGrp, CStr(info(4))
            Else
                PutText ws, r, cDesc, "NOT FOUND IN PPG"
                PutText ws, r, cPack, ""
                PutText ws, r, cPGrp, ""
                PutText ws, r, cDBWGrp, ""
                mNotes = mNotes & "Row " & r & ": '" & IIf(Len(caseV) > 0, caseV, itemV) & "' not found in PPG RAW. "
            End If

            store = ""
            If Len(caseV) > 0 Then
                If dApl.Exists(CodeKey(caseV)) Then store = CStr(dApl(CodeKey(caseV)))
            End If
            If Len(store) = 0 And Len(itemV) > 0 Then
                If dApl.Exists(CodeKey(itemV)) Then store = CStr(dApl(CodeKey(itemV)))
            End If
            PutText ws, r, cStore, store

            If Not ws.Cells(r, cPromo).HasFormula Then _
                ws.Cells(r, cPromo).Formula = "=IF(R" & r & "="""","""",R" & r & "-N" & r & ")"
            If Not ws.Cells(r, cTotal).HasFormula Then _
                ws.Cells(r, cTotal).Formula = "=(J" & r & "*(SUM(K" & r & ":M" & r & ")))+IF(N" & r & "="""",0,N" & r & ")"
        End If
    Next r

    SetNote ws, mNotes
    LookupRows = True
    Exit Function
EH:
    Ask "Lookup could not be completed." & vbCrLf & vbCrLf & Err.Description, vbCritical, "DBW Lookup"
End Function

'=========================================================
' WORKSHEET CHANGE HANDLER (called from the Dashboard sheet module)
'=========================================================
Public Sub HandleDashboardChange(ByVal ws As Worksheet, ByVal Target As Range)
    Dim rngRate As Range, rngCI As Range, a As Range
    Dim r As Long, k As Long, pop As Long, warned As Boolean, edited As Long

    '--- only one rate field per line ---
    Set rngRate = Intersect(Target, ws.Range(ws.Cells(FIRST_ROW, cRate1), ws.Cells(LAST_ROW, cRate3)))
    If Not rngRate Is Nothing Then
        For Each a In rngRate.Areas
            For r = a.Row To a.Row + a.Rows.Count - 1
                pop = Application.WorksheetFunction.Count(ws.Range(ws.Cells(r, cRate1), ws.Cells(r, cRate3)))
                If pop > 1 Then
                    For k = cRate3 To cRate1 Step -1
                        If pop > 1 Then
                            If Not Intersect(Target, ws.Cells(r, k)) Is Nothing Then
                                If IsNumeric(ws.Cells(r, k).Value2) And Not IsEmpty(ws.Cells(r, k).Value2) Then
                                    ws.Cells(r, k).ClearContents
                                    pop = pop - 1
                                    warned = True
                                End If
                            End If
                        End If
                    Next k
                End If
            Next r
        Next a
        If warned Then
            Ask "Only one rate field (Rate1, Rate2 or Rate3) can be populated per line." & vbCrLf & _
                   "The extra entry was removed.", vbExclamation, "One rate only"
        End If
    End If

    '--- Case / Item lookups ---
    Set rngCI = Intersect(Target, ws.Range(ws.Cells(FIRST_ROW, cCase), ws.Cells(LAST_ROW, cItem)))
    If Not rngCI Is Nothing Then
        For Each a In rngCI.Areas
            If a.Columns.Count = 1 And a.Column = cItem Then edited = cItem Else edited = cCase
            LookupRows ws, a.Row, a.Row + a.Rows.Count - 1, edited
        Next a
    End If
End Sub

'=========================================================
' DASHBOARD SETUP: text formats, one-rate validation, grey-out, totals
'=========================================================
Public Sub SetupDashboard()
    Dim ws As Worksheet, prevWs As Object, c As Long, f As String, cf As String
    Dim oEvt As Boolean, tc As Variant

    Set ws = SheetByName(DASH_SHEET)
    If ws Is Nothing Then Exit Sub
    oEvt = Application.EnableEvents
    Application.EnableEvents = False
    On Error GoTo EH

    ws.Range("C7:C8").NumberFormat = "@"
    ws.Range(ws.Cells(FIRST_ROW, cClient), ws.Cells(LAST_ROW, cStore)).NumberFormat = "@"
    ws.Range(ws.Cells(FIRST_ROW, cAcosta), ws.Cells(LAST_ROW, cClientEvt)).NumberFormat = "@"
    ws.Range(ws.Cells(FIRST_ROW, cDesc), ws.Cells(LAST_ROW, cDBWGrp)).NumberFormat = "@"

    Set prevWs = ActiveSheet
    ws.Activate
    For c = cRate1 To cRate3
        Select Case c
            Case cRate1
                f = "=COUNT($L17:$M17)=0": cf = "=COUNT($L17:$M17)>0"
            Case cRate2
                f = "=COUNT($K17,$M17)=0": cf = "=COUNT($K17,$M17)>0"
            Case Else
                f = "=COUNT($K17:$L17)=0": cf = "=COUNT($K17:$L17)>0"
        End Select
        ws.Cells(FIRST_ROW, c).Select
        With ws.Range(ws.Cells(FIRST_ROW, c), ws.Cells(LAST_ROW, c))
            .Validation.Delete
            .Validation.Add Type:=xlValidateCustom, AlertStyle:=xlValidAlertStop, Formula1:=f
            .Validation.IgnoreBlank = True
            .Validation.ErrorTitle = "One rate only"
            .Validation.ErrorMessage = "Only one rate field (Rate1, Rate2 or Rate3) can be populated per line. Clear the other rate first."
            .FormatConditions.Delete
            With .FormatConditions.Add(Type:=xlExpression, Formula1:=cf)
                .Interior.Color = RGB(166, 166, 166)
            End With
        End With
    Next c
    ws.Cells(FIRST_ROW, cCase).Select
    If Not prevWs Is Nothing Then prevWs.Activate

    For Each tc In Array("J", "N", "Q", "R")
        ws.Range(tc & TOTAL_ROW).Formula = "=SUM(" & tc & FIRST_ROW & ":" & tc & LAST_ROW & ")"
    Next tc

    Application.EnableEvents = oEvt
    Exit Sub
EH:
    Application.EnableEvents = oEvt
    Ask "Dashboard setup failed: " & Err.Description, vbCritical, "DBW Setup"
End Sub

'=========================================================
' BUTTON: SEARCH  (Case or Item -> product details in the filter box)
'=========================================================
Public Sub SearchProduct()
    Dim ws As Worksheet, caseV As String, itemV As String, info As Variant, oEvt As Boolean

    Set ws = SheetByName(DASH_SHEET)
    caseV = Txt(ws.Range("C7").Value2)
    itemV = Txt(ws.Range("C8").Value2)
    If Len(caseV) = 0 And Len(itemV) = 0 Then
        Ask "Enter a Case or an Item (only one is required), then click SEARCH.", vbInformation, "SEARCH"
        Exit Sub
    End If

    oEvt = Application.EnableEvents
    On Error GoTo EH
    Application.EnableEvents = False
    BuildIndexes
    mNotes = ""
    ResolveCaseItem caseV, itemV, (Len(caseV) = 0)
    ws.Range("C7:C8").NumberFormat = "@"
    ws.Range("C7").Value2 = caseV
    ws.Range("C8").Value2 = itemV
    ws.Range("E7:E11").ClearContents

    If Len(caseV) > 0 And dPpg.Exists(CodeKey(caseV)) Then
        info = dPpg(CodeKey(caseV))
        ws.Range("E7").Value2 = info(0)
        ws.Range("E8").Value2 = info(2)
        ws.Range("E9").Value2 = SizeOf(CStr(info(1)))
        ws.Range("E10").Value2 = info(3)
        ws.Range("E11").Value2 = info(4)
        SetNote ws, mNotes
    Else
        SetNote ws, "'" & IIf(Len(caseV) > 0, caseV, itemV) & "' was not found in PPG RAW."
        Ask "'" & IIf(Len(caseV) > 0, caseV, itemV) & "' was not found in PPG RAW.", vbExclamation, "SEARCH"
    End If
    Application.EnableEvents = oEvt
    Exit Sub
EH:
    Application.EnableEvents = oEvt
    Ask "Search failed: " & Err.Description, vbCritical, "SEARCH"
End Sub

'=========================================================
' BUTTON: CLEAR
'=========================================================
Public Sub ClearDashboard()
    Dim ws As Worksheet
    If Ask("Clear the search filters and all DBW lines?", vbQuestion + vbYesNo + vbDefaultButton2, "CLEAR") <> vbYes Then Exit Sub
    Set ws = SheetByName(DASH_SHEET)
    On Error GoTo EH
    SetBusy True
    ws.Range("C7:C8").ClearContents
    ws.Range("E7:E11").ClearContents
    ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(LAST_ROW, cDBWGrp)).ClearContents
    ws.Range(ws.Cells(FIRST_ROW, cAcosta), ws.Cells(LAST_ROW, cClientEvt)).Interior.Pattern = xlNone
    ws.Cells(FIRST_ROW, cPromo).Formula = "=IF(R17="""","""",R17-N17)"
    ws.Cells(FIRST_ROW, cTotal).Formula = "=(J17*(SUM(K17:M17)))+IF(N17="""",0,N17)"
    SetNote ws, ""
    SetBusy False
    Exit Sub
EH:
    SetBusy False
    Ask "Clear failed: " & Err.Description, vbCritical, "CLEAR"
End Sub

'=========================================================
' BUTTON: REFRESH
'=========================================================
Public Sub RefreshDashboard()
    Dim ws As Worksheet, lastR As Long
    Set ws = SheetByName(DASH_SHEET)
    On Error GoTo EH
    SetBusy True
    SetupDashboard
    lastR = LastDataRow(ws)
    If lastR >= FIRST_ROW Then LookupRows ws, FIRST_ROW, lastR, 0
    SetBusy False
    If Len(Txt(ws.Range("C7").Value2)) > 0 Or Len(Txt(ws.Range("C8").Value2)) > 0 Then SearchProduct
    Exit Sub
EH:
    SetBusy False
    Ask "Refresh failed: " & Err.Description, vbCritical, "REFRESH"
End Sub

'=========================================================
' BUTTON: IMPORT RAW DATA
'=========================================================
Public Sub ImportRawData()
    Dim titles As Variant, targets As Variant, i As Long, fn As Variant, done As String

    titles = Array("Contract Feeds", "PPG Report (Product Data)", "APL Report")
    targets = Array(CF_SHEET, PPG_SHEET, APL_SHEET)
    On Error GoTo EH
    For i = 0 To 2
        fn = Application.GetOpenFilename("Excel files (*.xlsx;*.xlsm;*.xls;*.xlsb),*.xlsx;*.xlsm;*.xls;*.xlsb", , _
            "Select the " & titles(i) & " file (Cancel = keep the current " & targets(i) & ")")
        If VarType(fn) <> vbBoolean Then
            ImportOne CStr(fn), CStr(targets(i))
            done = done & vbCrLf & " - " & targets(i)
        End If
    Next i
    If Len(done) > 0 Then
        Ask "Imported:" & done, vbInformation, "IMPORT RAW DATA"
    Else
        Ask "No file was selected. Nothing was changed.", vbInformation, "IMPORT RAW DATA"
    End If
    Exit Sub
EH:
    SetBusy False
    Application.CutCopyMode = False
    Ask "Import failed: " & Err.Description, vbCritical, "IMPORT RAW DATA"
End Sub

Private Sub ImportOne(ByVal filePath As String, ByVal sheetName As String)
    Dim wb As Workbook, src As Worksheet, dest As Worksheet, lastCell As Range, lr As Long, lc As Long
    Dim oAlerts As Boolean

    Set dest = SheetByName(sheetName)
    If dest Is Nothing Then Err.Raise vbObjectError + 2010, "modDBW", "Sheet '" & sheetName & "' was not found."
    oAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False
    Set wb = Workbooks.Open(filePath, UpdateLinks:=0, ReadOnly:=True)
    On Error GoTo EH
    Set src = wb.Worksheets(1)
    Set lastCell = src.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If lastCell Is Nothing Then Err.Raise vbObjectError + 2011, "modDBW", "The selected file is empty."
    lr = lastCell.Row
    Set lastCell = src.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    lc = lastCell.Column

    If dest.AutoFilterMode Then dest.AutoFilterMode = False
    dest.Cells.Clear
    src.Range(src.Cells(1, 1), src.Cells(lr, lc)).Copy dest.Range("A1")
    Application.CutCopyMode = False
    wb.Close SaveChanges:=False
    Application.DisplayAlerts = oAlerts
    Application.ScreenUpdating = True

    Select Case sheetName
        Case PPG_SHEET
            NeedCol dest, "Product": NeedCol dest, "Description": NeedCol dest, "Packed Size": NeedCol dest, "Pack"
            NeedCol dest, "P-Group Description": NeedCol dest, "Item UPC": NeedCol dest, "DBW-Group Description"
        Case APL_SHEET
            NeedCol dest, "Product": NeedCol dest, "Customer Prod. Code 1"
        Case CF_SHEET
            NeedCol dest, "EVENT #": NeedCol dest, "START ORDER": NeedCol dest, "STOP ORDER"
            NeedCol dest, "CLIENT EVENT": NeedCol dest, "CUSTOMER EVENT": NeedCol dest, "CODE": NeedCol dest, "RATE"
    End Select
    Exit Sub
EH:
    Dim em As String
    em = Err.Description
    On Error Resume Next
    wb.Close SaveChanges:=False
    Application.DisplayAlerts = oAlerts
    Application.ScreenUpdating = True
    On Error GoTo 0
    Err.Raise vbObjectError + 2012, "modDBW", em
End Sub

'=========================================================
' CONTRACT FEEDS VALIDATION
'=========================================================
Private Function ReadCol(ByVal ws As Worksheet, ByVal col As Long, ByVal r1 As Long, ByVal r2 As Long) As Variant
    'Always returns a 2D array (1-based), even for a single cell
    Dim a() As Variant
    If r1 = r2 Then
        ReDim a(1 To 1, 1 To 1)
        a(1, 1) = ws.Cells(r1, col).Value2
        ReadCol = a
    Else
        ReadCol = ws.Range(ws.Cells(r1, col), ws.Cells(r2, col)).Value2
    End If
End Function

Private Function NumVal(ByVal v As Variant, ByRef ok As Boolean) As Double
    ok = False
    If IsError(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbString Then
        If Len(Trim$(CStr(v))) = 0 Then Exit Function
    End If
    If IsNumeric(v) Then
        NumVal = CDbl(v)
        ok = True
    End If
End Function

Private Function CodeKey(ByVal s As String) As String
    'Case codes compared case-insensitively and without leading zeros (protects against numeric CODE cells)
    Dim p As Long
    s = UCase$(Trim$(s))
    p = 1
    Do While p < Len(s)
        If Mid$(s, p, 1) <> "0" Then Exit Do
        p = p + 1
    Loop
    CodeKey = Mid$(s, p)
End Function

'res(i,1)=Acosta Event #, (i,2)=Customer Event #, (i,3)=Client Event #, (i,4)=reason when unmatched, (i,5)=info note
Private Function ValidateContracts(ByVal n As Long, ByRef caseV() As String, ByRef rateV() As Double, _
        ByRef hasRate() As Boolean, ByRef sDate() As Double, ByRef eDate() As Double, _
        ByRef res() As String, ByRef cfNote As String) As Boolean

    Const CHUNK As Long = 100000
    Dim ws As Worksheet, dWant As Object, dCand As Object, dHdr As Object, col As Collection
    Dim cEvt As Long, cSO As Long, cSTO As Long, cCli As Long, cCus As Long, cCode As Long, cRate As Long
    Dim lastR As Long, r1 As Long, r2 As Long, i As Long, k As Long, m As Long
    Dim aEvt As Variant, aSO As Variant, aSTO As Variant, aCli As Variant, aCus As Variant, aCode As Variant, aRate As Variant
    Dim code As String, ev As String, cu As String, cl As String, rt As Double, okR As Boolean
    Dim cand As Variant, hdr As Variant, best As Variant, bestGap As Double, gap As Double
    Dim rateMatch As Long, fullMatch As Long, rates As String, nRates As Long
    Dim ds As Double, de As Double

    On Error GoTo EH
    Set ws = SheetByName(CF_SHEET)
    If ws Is Nothing Then Err.Raise vbObjectError + 2020, "modDBW", "Sheet '" & CF_SHEET & "' was not found."
    cEvt = NeedCol(ws, "EVENT #")
    cSO = NeedCol(ws, "START ORDER")
    cSTO = NeedCol(ws, "STOP ORDER")
    cCli = NeedCol(ws, "CLIENT EVENT")
    cCus = NeedCol(ws, "CUSTOMER EVENT")
    cCode = NeedCol(ws, "CODE")
    cRate = NeedCol(ws, "RATE")

    Set dWant = CreateObject("Scripting.Dictionary")
    Set dCand = CreateObject("Scripting.Dictionary")
    Set dHdr = CreateObject("Scripting.Dictionary")
    For i = 1 To n
        code = CodeKey(caseV(i))
        If Len(code) > 0 Then dWant(code) = True
    Next i

    lastR = LastRowOf(ws, cCode)
    k = LastRowOf(ws, cEvt): If k > lastR Then lastR = k
    k = LastRowOf(ws, cRate): If k > lastR Then lastR = k
    If lastR >= ws.Rows.Count Then
        cfNote = "Contract Feeds RAW fills the entire worksheet (" & Format$(lastR, "#,##0") & " rows); records beyond the sheet limit may be missing."
    End If

    r1 = 2
    Do While r1 <= lastR
        r2 = r1 + CHUNK - 1
        If r2 > lastR Then r2 = lastR
        aEvt = ReadCol(ws, cEvt, r1, r2)
        aSO = ReadCol(ws, cSO, r1, r2)
        aSTO = ReadCol(ws, cSTO, r1, r2)
        aCli = ReadCol(ws, cCli, r1, r2)
        aCus = ReadCol(ws, cCus, r1, r2)
        aCode = ReadCol(ws, cCode, r1, r2)
        aRate = ReadCol(ws, cRate, r1, r2)
        For i = 1 To r2 - r1 + 1
            code = Txt(aCode(i, 1))
            If Len(code) = 0 Then
                ev = Txt(aEvt(i, 1))
                If Len(ev) > 0 Then
                    cu = Txt(aCus(i, 1)): cl = Txt(aCli(i, 1))
                    If Len(cu) > 0 Or Len(cl) > 0 Then
                        If Not dHdr.Exists(ev) Then dHdr.Add ev, Array(cu, cl)
                    End If
                End If
            Else
                code = CodeKey(code)
                If dWant.Exists(code) Then
                    rt = NumVal(aRate(i, 1), okR)
                    If okR Then
                        If Not dCand.Exists(code) Then
                            Set col = New Collection
                            dCand.Add code, col
                        End If
                        dCand(code).Add Array(Txt(aEvt(i, 1)), ToSerial(aSO(i, 1)), ToSerial(aSTO(i, 1)), rt, _
                                              Txt(aCus(i, 1)), Txt(aCli(i, 1)))
                    End If
                End If
            End If
        Next i
        Application.StatusBar = "Validating against Contract Feeds... " & Format$(r2 / lastR, "0%")
        r1 = r2 + 1
    Loop
    Application.StatusBar = False

    For i = 1 To n
        For k = 1 To 5: res(i, k) = "": Next k
        code = CodeKey(caseV(i))
        If Len(code) = 0 Then
            res(i, 4) = "No Case to validate"
        ElseIf Not dCand.Exists(code) Then
            res(i, 4) = "Case " & caseV(i) & " not found in Contract Feeds (EVENT ITEM RATE rows)"
        ElseIf Not hasRate(i) Then
            res(i, 4) = "No rate entered in the DBW"
        ElseIf sDate(i) = 0 Or eDate(i) = 0 Then
            res(i, 4) = "Performance Start/End Date missing"
        Else
            rateMatch = 0: fullMatch = 0: rates = "": nRates = 0
            bestGap = 1E+30
            best = Empty
            Set col = dCand(code)
            For m = 1 To col.Count
                cand = col(m)
                If nRates < 3 Then
                    If InStr(1, "|" & rates & "|", "|" & CStr(cand(3)) & "|") = 0 Then
                        rates = rates & IIf(Len(rates) > 0, "|", "") & CStr(cand(3))
                        nRates = nRates + 1
                    End If
                End If
                If Abs(rateV(i) - CDbl(cand(3))) <= RATE_TOLERANCE Then
                    rateMatch = rateMatch + 1
                    ds = CDbl(cand(1)): de = CDbl(cand(2))
                    If ds > 0 And de > 0 Then
                        If sDate(i) >= ds - DATE_TOLERANCE_DAYS And eDate(i) <= de + DATE_TOLERANCE_DAYS _
                           And sDate(i) <= de + DATE_TOLERANCE_DAYS And eDate(i) >= ds - DATE_TOLERANCE_DAYS Then
                            fullMatch = fullMatch + 1
                            gap = Abs(sDate(i) - ds) + Abs(eDate(i) - de)
                            If gap < bestGap Then
                                bestGap = gap
                                best = cand
                            End If
                        End If
                    End If
                End If
            Next m
            If fullMatch > 0 Then
                res(i, 1) = CStr(best(0))
                res(i, 2) = CStr(best(4))
                res(i, 3) = CStr(best(5))
                If dHdr.Exists(res(i, 1)) Then
                    hdr = dHdr(res(i, 1))
                    If Len(CStr(hdr(0))) > 0 Then res(i, 2) = CStr(hdr(0))
                    If Len(CStr(hdr(1))) > 0 Then res(i, 3) = CStr(hdr(1))
                End If
                If fullMatch > 1 Then res(i, 5) = fullMatch & " contract records matched; the closest dates (Event " & res(i, 1) & ") were used"
            ElseIf rateMatch = 0 Then
                res(i, 4) = "Rate " & CStr(rateV(i)) & " does not match the contract rate (" & Replace(rates, "|", ", ") & ")"
            Else
                res(i, 4) = "Performance dates are outside the contract Start/Stop Order window (+/- " & DATE_TOLERANCE_DAYS & " days)"
            End If
        End If
    Next i
    ValidateContracts = True
    Exit Function
EH:
    Application.StatusBar = False
    Ask "Contract validation failed:" & vbCrLf & vbCrLf & Err.Description, vbCritical, "Contract Validation"
End Function

'=========================================================
' SORTING HELPERS
'=========================================================
Private Sub SortKeys(ByRef keys() As String, ByRef ord() As Long, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, pivot As String, t As Long
    i = lo: j = hi
    pivot = keys(ord((lo + hi) \ 2))
    Do While i <= j
        Do While keys(ord(i)) < pivot: i = i + 1: Loop
        Do While keys(ord(j)) > pivot: j = j - 1: Loop
        If i <= j Then
            t = ord(i): ord(i) = ord(j): ord(j) = t
            i = i + 1: j = j - 1
        End If
    Loop
    If lo < j Then SortKeys keys, ord, lo, j
    If i < hi Then SortKeys keys, ord, i, hi
End Sub

Private Function PadKey(ByVal s As String) As String
    PadKey = Right$(Space$(20) & UCase$(Trim$(s)), 20)
End Function

Private Sub PutSubtotal(ByRef outV() As Variant, ByVal m As Long, ByVal firstRow As Long, ByVal label As String)
    Dim cols As Variant, idx As Variant, k As Long, lastRow As Long
    cols = Array("J", "N", "Q", "R")
    idx = Array(cUnits, cAdmin, cPromo, cTotal)
    lastRow = FIRST_ROW + m - 2
    outV(m, cCase) = label
    For k = 0 To 3
        outV(m, idx(k)) = "=SUBTOTAL(9," & cols(k) & firstRow & ":" & cols(k) & lastRow & ")"
    Next k
End Sub

Private Function SafeSheetName(ByVal s As String) As String
    Dim ch As Variant
    For Each ch In Array("\", "/", "?", "*", "[", "]", ":")
        s = Replace(s, CStr(ch), "-")
    Next ch
    s = Trim$(s)
    If Len(s) > 31 Then s = Left$(s, 31)
    SafeSheetName = s
End Function

'=========================================================
' BUTTON: GENERATE DBW
'=========================================================
Public Sub GenerateDBW()
    Dim wsD As Worksheet, wsO As Worksheet, wbT As Workbook, wbN As Workbook
    Dim lastR As Long, r As Long, n As Long, i As Long, j As Long, k As Long, c As Long, rr As Long
    Dim v As Variant, rowIdx() As Long, issues As String, nIssues As Long, rc As Long, ok As Boolean
    Dim caseV() As String, rateV() As Double, hasRate() As Boolean, sDate() As Double, eDate() As Double
    Dim res() As String, cfNote As String, subGroup As Boolean
    Dim gName() As String, keys() As String, ord() As Long, pg As String
    Dim outV() As Variant, kind() As Long, bad() As Boolean, maxRows As Long, m As Long
    Dim g As Long, curGK As String, curSK As String, subOpen As Boolean, grpFirst As Long, subFirst As Long
    Dim gk As String, sk As String, subLbl As String, curSubLbl As String, curGName As String
    Dim tplPath As String, shName As String, lastOut As Long, lastTpl As Long, d As Double
    Dim outPath As String, dlDir As String, matched As Long, unmatched As String, nUnm As Long, multiNote As String
    Dim oAlerts As Boolean, tmp As Variant, lbl As Variant, nm As String, clmNo As String
    Dim rowRng As Range, sortTxt As String, fl() As Boolean

    Set wsD = SheetByName(DASH_SHEET)
    lastR = LastDataRow(wsD)
    If lastR < FIRST_ROW Then
        Ask "There are no DBW lines. Enter a Case or an Item in row " & FIRST_ROW & " and below first.", vbInformation, "GENERATE DBW"
        Exit Sub
    End If

    oAlerts = Application.DisplayAlerts
    On Error GoTo EH
    SetBusy True
    If Not LookupRows(wsD, FIRST_ROW, lastR, 0) Then GoTo Done
    SetBusy True

    '--- collect lines ---
    ReDim rowIdx(1 To lastR - FIRST_ROW + 1)
    For r = FIRST_ROW To lastR
        If Len(Txt(wsD.Cells(r, cCase).Value2)) > 0 Or Len(Txt(wsD.Cells(r, cItem).Value2)) > 0 Then
            n = n + 1
            rowIdx(n) = r
        End If
    Next r
    If n = 0 Then
        Ask "There are no DBW lines to generate.", vbInformation, "GENERATE DBW"
        GoTo Done
    End If
    v = wsD.Range(wsD.Cells(FIRST_ROW, 1), wsD.Cells(lastR, cDBWGrp)).Value2

    ReDim caseV(1 To n): ReDim rateV(1 To n): ReDim hasRate(1 To n)
    ReDim sDate(1 To n): ReDim eDate(1 To n): ReDim res(1 To n, 1 To 5)
    ReDim gName(1 To n): ReDim keys(1 To n): ReDim ord(1 To n): ReDim bad(1 To n)

    '--- pre-checks ---
    For i = 1 To n
        rr = rowIdx(i) - FIRST_ROW + 1
        caseV(i) = Txt(v(rr, cCase))
        rc = 0
        For c = cRate1 To cRate3
            d = NumVal(v(rr, c), ok)
            If ok Then
                rc = rc + 1
                If rc = 1 Then rateV(i) = d: hasRate(i) = True
            End If
        Next c
        sDate(i) = ToSerial(v(rr, cStart))
        eDate(i) = ToSerial(v(rr, cEnd))
        tmp = NumVal(v(rr, cUnits), ok)
        If Not ok Then
            issues = issues & "Row " & rowIdx(i) & ": Cases or Units is missing" & vbCrLf: nIssues = nIssues + 1
        End If
        If rc = 0 Then
            issues = issues & "Row " & rowIdx(i) & ": no rate entered" & vbCrLf: nIssues = nIssues + 1
        ElseIf rc > 1 Then
            issues = issues & "Row " & rowIdx(i) & ": more than one rate entered" & vbCrLf: nIssues = nIssues + 1
        End If
        If Txt(v(rr, cDesc)) = "NOT FOUND IN PPG" Then
            issues = issues & "Row " & rowIdx(i) & ": Case/Item not found in PPG RAW" & vbCrLf: nIssues = nIssues + 1
        End If
    Next i
    If nIssues > 0 Then
        If nIssues > 12 Then
            tmp = Split(issues, vbCrLf)
            issues = ""
            For k = 0 To 11: issues = issues & tmp(k) & vbCrLf: Next k
            issues = issues & "... and " & (nIssues - 12) & " more" & vbCrLf
        End If
        SetBusy False
        If Ask("The following lines need attention:" & vbCrLf & vbCrLf & issues & vbCrLf & _
                  "Generate the DBW anyway?", vbExclamation + vbYesNo + vbDefaultButton2, "GENERATE DBW") <> vbYes Then GoTo Done
        SetBusy True
    End If

    SetBusy False
    subGroup = (Ask("Sort order: Group by P-Group Description (DBW-Group Description when blank)." & vbCrLf & vbCrLf & _
        "Also sub-group each group by Customer Event # and then Client Event #?", _
        vbQuestion + vbYesNo + vbDefaultButton2, "GENERATE DBW - Sub-grouping") = vbYes)
    SetBusy True

    '--- contract validation ---
    If Not ValidateContracts(n, caseV, rateV, hasRate, sDate, eDate, res, cfNote) Then GoTo Done

    wsD.Range(wsD.Cells(FIRST_ROW, cAcosta), wsD.Cells(lastR, cClientEvt)).ClearContents
    wsD.Range(wsD.Cells(FIRST_ROW, cAcosta), wsD.Cells(lastR, cClientEvt)).Interior.Pattern = xlNone
    For i = 1 To n
        r = rowIdx(i)
        If Len(res(i, 4)) = 0 Then
            matched = matched + 1
            For k = 1 To 3
                If Len(res(i, k)) > 0 Then wsD.Cells(r, cAcosta + k - 1).Value2 = res(i, k)
            Next k
            If Len(res(i, 5)) > 0 Then multiNote = multiNote & "Row " & r & ": " & res(i, 5) & ". "
        Else
            bad(i) = True
            wsD.Range(wsD.Cells(r, cAcosta), wsD.Cells(r, cClientEvt)).Interior.Color = RGB(255, 199, 206)
            nUnm = nUnm + 1
            If nUnm <= 5 Then unmatched = unmatched & "Row " & r & ": " & res(i, 4) & ". "
        End If
    Next i
    If nUnm > 5 Then unmatched = unmatched & "... and " & (nUnm - 5) & " more unmatched. "
    SetNote wsD, mNotes & "Contract match " & matched & "/" & n & ". " & unmatched & multiNote & cfNote

    '--- grouping and sorting ---
    For i = 1 To n
        rr = rowIdx(i) - FIRST_ROW + 1
        pg = Txt(v(rr, cPGrp))
        If Len(pg) = 0 Then pg = Txt(v(rr, cDBWGrp))
        If Len(pg) = 0 Then pg = "(No Group)"
        gName(i) = pg
        If pg = "(No Group)" Then gk = Chr$(255) Else gk = UCase$(pg)
        keys(i) = gk & Chr$(1)
        If subGroup Then keys(i) = keys(i) & PadKey(res(i, 2)) & Chr$(1) & PadKey(res(i, 3)) & Chr$(1)
        keys(i) = keys(i) & Format$(i, "000000")
        ord(i) = i
    Next i
    If n > 1 Then SortKeys keys, ord, 1, n

    '--- build output rows in memory ---
    maxRows = n * 5 + 10
    ReDim outV(1 To maxRows, 1 To cDBWGrp)
    ReDim kind(1 To maxRows)
    ReDim fl(1 To maxRows)
    For j = 1 To n
        i = ord(j)
        If gName(i) = "(No Group)" Then gk = Chr$(255) Else gk = UCase$(gName(i))
        sk = PadKey(res(i, 2)) & Chr$(1) & PadKey(res(i, 3))
        subLbl = "Customer Event # " & IIf(Len(res(i, 2)) > 0, res(i, 2), "(none)") & _
                 "  /  Client Event # " & IIf(Len(res(i, 3)) > 0, res(i, 3), "(none)")

        If j = 1 Then
            g = 0: curGK = Chr$(0)
        End If
        If gk <> curGK Then
            If j > 1 Then
                If subOpen Then
                    m = m + 1: kind(m) = 4: PutSubtotal outV, m, subFirst, "Subtotal - " & curSubLbl
                    subOpen = False
                End If
                m = m + 1: kind(m) = 2: PutSubtotal outV, m, grpFirst, "Subtotal - Group " & g & " - " & curGName
            End If
            g = g + 1
            m = m + 1: kind(m) = 1
            outV(m, 1) = "Group " & g & " - " & gName(i)
            grpFirst = FIRST_ROW + m
            curGK = gk: curGName = gName(i): curSK = Chr$(0)
        End If
        If subGroup Then
            If Not subOpen Or sk <> curSK Then
                If subOpen Then
                    m = m + 1: kind(m) = 4: PutSubtotal outV, m, subFirst, "Subtotal - " & curSubLbl
                End If
                m = m + 1: kind(m) = 3
                outV(m, 1) = "      " & subLbl
                subFirst = FIRST_ROW + m
                curSK = sk: curSubLbl = subLbl: subOpen = True
            End If
        End If

        m = m + 1: kind(m) = 0: fl(m) = bad(i)
        rr = rowIdx(i) - FIRST_ROW + 1
        For c = 1 To cDBWGrp
            Select Case c
                Case cAcosta, cCustEvt, cClientEvt
                    If Len(res(i, c - cAcosta + 1)) > 0 Then outV(m, c) = res(i, c - cAcosta + 1)
                Case cPromo
                    outV(m, c) = "=IF(R" & (FIRST_ROW + m - 1) & "="""","""",R" & (FIRST_ROW + m - 1) & "-N" & (FIRST_ROW + m - 1) & ")"
                Case cTotal
                    outV(m, c) = "=(J" & (FIRST_ROW + m - 1) & "*(SUM(K" & (FIRST_ROW + m - 1) & ":M" & (FIRST_ROW + m - 1) & ")))+IF(N" & _
                                 (FIRST_ROW + m - 1) & "="""",0,N" & (FIRST_ROW + m - 1) & ")"
                Case cStart, cEnd
                    d = ToSerial(v(rr, c))
                    If d > 0 Then outV(m, c) = d
                Case Else
                    If Not IsError(v(rr, c)) Then
                        If Not IsEmpty(v(rr, c)) Then outV(m, c) = v(rr, c)
                    End If
            End Select
        Next c
    Next j
    If subOpen Then
        m = m + 1: kind(m) = 4: PutSubtotal outV, m, subFirst, "Subtotal - " & curSubLbl
    End If
    m = m + 1: kind(m) = 2: PutSubtotal outV, m, grpFirst, "Subtotal - Group " & g & " - " & curGName
    lastOut = FIRST_ROW + m - 1

    '--- create the output sheet from the template ---
    tplPath = ThisWorkbook.Path & "\RAW Files\" & TEMPLATE_FILE
    If Len(Dir(tplPath)) = 0 Then
        Err.Raise vbObjectError + 2030, "modDBW", "The DBW template was not found:" & vbCrLf & tplPath
    End If
    clmNo = Txt(wsD.Range("L7").Value2)
    shName = SafeSheetName("DBW " & clmNo)
    If Len(Trim$(clmNo)) = 0 Then shName = "DBW"

    Application.DisplayAlerts = False
    Set wsO = SheetByName(shName)
    If Not wsO Is Nothing Then wsO.Delete
    Set wbT = Workbooks.Open(tplPath, UpdateLinks:=0, ReadOnly:=True)
    wbT.Worksheets(1).Copy After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
    Set wsO = ActiveSheet
    wbT.Close SaveChanges:=False
    Set wbT = Nothing
    wsO.Name = shName
    Application.DisplayAlerts = oAlerts
    SetBusy True

    lastTpl = wsO.UsedRange.Row + wsO.UsedRange.Rows.Count - 1
    If lastTpl < lastOut Then lastTpl = lastOut
    wsO.Range(wsO.Cells(FIRST_ROW, 1), wsO.Cells(lastTpl, cDBWGrp)).ClearContents
    wsO.Range(wsO.Cells(19, 1), wsO.Cells(19, cDBWGrp)).Copy
    wsO.Range(wsO.Cells(FIRST_ROW, 1), wsO.Cells(lastOut, cDBWGrp)).PasteSpecial xlPasteFormats
    Application.CutCopyMode = False
    If lastOut < lastTpl Then wsO.Rows(lastOut + 1 & ":" & lastTpl).Delete
    wsO.Range(wsO.Cells(FIRST_ROW, cCase), wsO.Cells(lastOut, cClientEvt)).NumberFormat = "@"

    wsO.Range(wsO.Cells(FIRST_ROW, 1), wsO.Cells(lastOut, cDBWGrp)).Value2 = SliceRows(outV, m, cDBWGrp)

    '--- totals row ---
    For Each lbl In Array("J", "N", "Q", "R")
        wsO.Range(lbl & TOTAL_ROW).Formula = "=SUBTOTAL(9," & lbl & FIRST_ROW & ":" & lbl & lastOut & ")"
    Next lbl

    '--- header block, sort text, notes ---
    For r = 2 To 12
        wsO.Cells(r, 2).NumberFormat = wsD.Cells(r, 12).NumberFormat
        wsO.Cells(r, 2).Value2 = wsD.Cells(r, 12).Value2
    Next r
    If subGroup Then
        sortTxt = "Sort by P-Group Description (DBW-Group Description if blank), Customer Event #, Client Event #"
    Else
        sortTxt = "Sort by P-Group Description (DBW-Group Description if blank)"
    End If
    wsO.Range("A1").Value2 = "Subtotal Report:  " & sortTxt
    With wsO.Range("F7:K11")
        .Merge
        .WrapText = True
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlTop
        .Value2 = "Generated " & Format$(Now, "mm/dd/yyyy hh:nn") & " - " & n & " line(s), " & g & " group(s)" & vbLf & _
                  "Contract validation: " & matched & " of " & n & " line(s) matched" & _
                  IIf(nUnm > 0, vbLf & nUnm & " line(s) not matched (highlighted red) - see the Dashboard note", "") & _
                  IIf(Len(cfNote) > 0, vbLf & cfNote, "")
    End With

    '--- row formatting ---
    For i = 1 To m
        Select Case kind(i)
            Case 0
                If fl(i) Then wsO.Range(wsO.Cells(FIRST_ROW + i - 1, 1), wsO.Cells(FIRST_ROW + i - 1, cDBWGrp)).Interior.Color = RGB(255, 199, 206)
            Case Else
                Set rowRng = wsO.Range(wsO.Cells(FIRST_ROW + i - 1, 1), wsO.Cells(FIRST_ROW + i - 1, cDBWGrp))
                rowRng.Font.Bold = True
                Select Case kind(i)
                    Case 1: rowRng.Interior.Color = RGB(189, 215, 238)
                    Case 2: rowRng.Interior.Color = RGB(221, 235, 247)
                    Case Else: rowRng.Interior.Color = RGB(242, 242, 242): rowRng.Font.Italic = True
                End Select
                If kind(i) = 2 Or kind(i) = 4 Then rowRng.Borders(xlEdgeTop).LineStyle = xlContinuous
        End Select
    Next i
    On Error Resume Next
    wsO.PageSetup.PrintArea = "$C$1:$V$" & lastOut
    On Error GoTo EH
    wsO.Activate
    wsO.Range("A1").Select

    '--- separate .xlsx file (Save As dialog, suggested name and folder pre-filled) ---
    dlDir = Environ$("USERPROFILE") & "\Downloads"
    If Len(Dir(dlDir, vbDirectory)) = 0 Then dlDir = ThisWorkbook.Path
    nm = "DBW_" & IIf(Len(clmNo) > 0, SafeSheetName(clmNo), "Claim") & "_" & Format$(Date, "yyyymmdd")
    outPath = dlDir & "\" & nm & ".xlsx"
    If Len(Dir(outPath)) > 0 Then outPath = dlDir & "\" & nm & "_" & Format$(Time, "hhnnss") & ".xlsx"
    If Not gTestMode Then
        SetBusy False
        tmp = Application.GetSaveAsFilename(InitialFileName:=outPath, _
              FileFilter:="Excel Workbook (*.xlsx),*.xlsx", Title:="Save the DBW as a separate file")
        SetBusy True
        If VarType(tmp) = vbBoolean Then outPath = "" Else outPath = CStr(tmp)
    End If
    If Len(outPath) > 0 Then
        If LCase$(Right$(outPath, 5)) <> ".xlsx" Then outPath = outPath & ".xlsx"
        Application.DisplayAlerts = False
        wsO.Copy
        Set wbN = ActiveWorkbook
        wbN.SaveAs Filename:=outPath, FileFormat:=xlOpenXMLWorkbook
        wbN.Close SaveChanges:=False
        Set wbN = Nothing
        Application.DisplayAlerts = oAlerts
    End If
    wsO.Activate

    SetBusy False
    Ask "DBW generated." & vbCrLf & vbCrLf & _
           "Sheet: " & shName & vbCrLf & _
           IIf(Len(outPath) > 0, "File: " & outPath, "Separate file: NOT saved (Save As was cancelled)") & vbCrLf & vbCrLf & _
           n & " line(s) in " & g & " group(s)" & vbCrLf & _
           "Contract matched: " & matched & "   Not matched: " & nUnm & _
           IIf(nUnm > 0, vbCrLf & "(not matched lines are highlighted red)", ""), vbInformation, "GENERATE DBW"
    Exit Sub

Done:
    Application.DisplayAlerts = oAlerts
    Application.StatusBar = False
    Application.CutCopyMode = False
    SetBusy False
    Exit Sub
EH:
    nm = Err.Description
    On Error Resume Next
    If Not wbN Is Nothing Then wbN.Close SaveChanges:=False
    If Not wbT Is Nothing Then wbT.Close SaveChanges:=False
    Application.DisplayAlerts = oAlerts
    Application.StatusBar = False
    Application.CutCopyMode = False
    SetBusy False
    On Error GoTo 0
    Ask "GENERATE DBW failed:" & vbCrLf & vbCrLf & nm, vbCritical, "GENERATE DBW"
End Sub

Private Function SliceRows(ByRef src() As Variant, ByVal nRows As Long, ByVal nCols As Long) As Variant
    Dim a() As Variant, r As Long, c As Long
    ReDim a(1 To nRows, 1 To nCols)
    For r = 1 To nRows
        For c = 1 To nCols
            a(r, c) = src(r, c)
        Next c
    Next r
    SliceRows = a
End Function
