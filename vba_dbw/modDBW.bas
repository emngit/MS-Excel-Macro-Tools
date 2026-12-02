Attribute VB_Name = "modDBW"
Option Explicit

'Unicode message box: MsgBox turns symbols such as the check mark / warning sign into "?"
#If VBA7 Then
Private Declare PtrSafe Function MessageBoxW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpText As LongPtr, _
                                                         ByVal lpCaption As LongPtr, ByVal uType As Long) As Long
#Else
Private Declare Function MessageBoxW Lib "user32" (ByVal hWnd As Long, ByVal lpText As Long, _
                                                 ByVal lpCaption As Long, ByVal uType As Long) As Long
#End If

'=========================================================
' ACOSTA DBW GENERATOR VALIDATION TOOL
' Buttons: CLEAR, REFRESH, SEARCH, IMPORT RAW DATA, GENERATE DBW
'=========================================================

Private Const DASH_SHEET As String = "Dashboard"
Private Const CF_SHEET As String = "Contract Feeds RAW"
Private Const PPG_SHEET As String = "PPG RAW"
Private Const APL_SHEET As String = "APL RAW"
Private Const TEMPLATE_FILE As String = "Proposed New DBWTemplate_11.20.2026.xlsx"

'Output (template) sheet layout
Public Const FIRST_ROW As Long = 17
Private Const TOTAL_ROW As Long = 16
'Dashboard layout is detected from the sheet itself (see LoadLayout), so the view can be edited freely
Private Const MAX_LINES As Long = 2000
Private dHdr As Long, dFirst As Long, dLast As Long, dTotal As Long
Private dInfoRow As Long, dInfoCol As Long
Private dNoteRow As Long, dNoteCol As Long
Private dFilt As Boolean, dFiltRow As Long, dFiltCol As Long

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
Private Const MULTI_MATCH_TXT As String = "MULTIPLE POTENTIAL MATCH"   'shown in Acosta Event # when a pasted line has several matches
Private Const EVENT_WINDOW_DAYS As Long = 7     'search window (days before / after) for the contract event lookup
Private Const RATE_TOLERANCE As Double = 0.005

'Lookup indexes (rebuilt on every public entry point)
Private dPpg As Object      'UCase(Product) -> Array(desc, packedSize, pack, pGroup, dbwGroup, itemCode)
Private dItem As Object     'UCase(itemCode) -> first Product
Private dItemCnt As Object  'UCase(itemCode) -> number of products sharing the item code
Private dApl As Object      'UCase(Product) -> Customer Prod. Code 1
Private dStore As Object    'UCase(Store Code) -> first Product that has it in APL RAW
Private dStoreCnt As Object 'UCase(Store Code) -> number of products sharing the store code
Private dCfRows As Object   'Contract Feeds index: CodeKey(CODE) -> Collection of rows
Private dCfHdr As Object    'Contract Feeds index: EVENT # -> Array(customer event, count, client event, count)
Private dCfCnt As Object    'Contract Feeds index (while building): "event|slot|value" -> occurrences
Private mCfStamp As String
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
    'Last non-empty row of a column. Not based on End(xlUp) / Find: those ignore rows hidden by an AutoFilter
    'and stop at the first gap when the bottom cell is filled.
    Dim ur As Range, last As Long, first As Long, v As Variant, i As Long
    Set ur = ws.UsedRange
    last = ur.Row + ur.Rows.Count - 1
    Do While last >= 1
        first = last - 999
        If first < 1 Then first = 1
        v = ReadCol(ws, col, first, last)
        For i = UBound(v, 1) To 1 Step -1
            If IsError(v(i, 1)) Then
                LastRowOf = first + i - 1: Exit Function
            ElseIf Not IsEmpty(v(i, 1)) Then
                If Len(CStr(v(i, 1))) > 0 Then LastRowOf = first + i - 1: Exit Function
            End If
        Next i
        last = first - 1
    Loop
    LastRowOf = 1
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
        If Len(ttl) = 0 Then ttl = Application.Name
        Ask = MessageBoxW(Application.hWnd, StrPtr(msg), StrPtr(ttl), btn)
    End If
End Function

'=========================================================
' LOOKUP INDEXES (PPG RAW / APL RAW)
'=========================================================
Private Sub BuildIndexes()
    Dim ws As Worksheet, v As Variant, r As Long, last As Long
    Dim cProd As Long, cDsc As Long, cPkSz As Long, cPk As Long, cPG As Long, cUpc As Long, cDG As Long
    Dim key As String, ic As String, sc As String

    Set dPpg = CreateObject("Scripting.Dictionary")
    Set dItem = CreateObject("Scripting.Dictionary")
    Set dItemCnt = CreateObject("Scripting.Dictionary")
    Set dApl = CreateObject("Scripting.Dictionary")
    Set dStore = CreateObject("Scripting.Dictionary")
    Set dStoreCnt = CreateObject("Scripting.Dictionary")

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
                If Not dApl.Exists(key) Then
                    dApl.Add key, StoreCode(Txt(v(r, cDsc)))
                    sc = UCase$(CStr(dApl(key)))
                    If Len(sc) > 0 Then
                        If Not dStore.Exists(sc) Then
                            dStore.Add sc, Txt(v(r, cProd))
                            dStoreCnt.Add sc, 1
                        Else
                            dStoreCnt(sc) = dStoreCnt(sc) + 1
                        End If
                    End If
                End If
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

'Finds the table header (Case / Item / Store Code), the header-values block (Claim Type...), the Note cell and
'the optional SEARCH FILTERS box on the Dashboard, wherever the user has moved them.
Private Function LoadLayout(ByVal ws As Worksheet, Optional ByVal quiet As Boolean = False) As Boolean
    Dim r As Long, v As Variant, f As Range, c As Long, found As Boolean

    dHdr = 0: dFilt = False: dInfoRow = 0: dNoteRow = 0
    v = ws.Range(ws.Cells(1, cCase), ws.Cells(120, cStore)).Value2
    For r = 1 To 120
        If LCase$(Trim$(Txt(v(r, 1)))) = "case" And LCase$(Trim$(Txt(v(r, 2)))) = "item" _
           And LCase$(Trim$(Txt(v(r, 3)))) = "store code" Then
            dHdr = r
            Exit For
        End If
    Next r
    If dHdr = 0 Then
        If Not quiet Then Ask "The DBW table header was not found on the Dashboard (expected the headers Case, Item and Store Code in columns C:E).", vbCritical, "DBW"
        Exit Function
    End If
    dTotal = dHdr + 1
    dFirst = dHdr + 2
    dLast = dFirst + MAX_LINES - 1

    'header values block: label "Claim Type", value in the cell to its right
    Set f = ws.Range(ws.Cells(1, 1), ws.Cells(dHdr, 14)).Find(What:="Claim Type", LookIn:=xlValues, LookAt:=xlPart, MatchCase:=False)
    If Not f Is Nothing Then
        dInfoRow = f.Row
        dInfoCol = f.Column + 1
    End If

    'note: merged cell (3+ columns wide) above the table that starts with "Note"
    For r = 1 To dHdr - 1
        For c = 1 To 2
            If ws.Cells(r, c).MergeCells Then
                If ws.Cells(r, c).MergeArea.Columns.Count >= 3 And ws.Cells(r, c).MergeArea.Row = r Then
                    If LCase$(Left$(Trim$(Txt(ws.Cells(r, c).Value2)), 4)) = "note" Then
                        dNoteRow = r: dNoteCol = c
                        found = True
                        Exit For
                    End If
                End If
            End If
        Next c
        If found Then Exit For
    Next r
    If Not found Then
        dNoteRow = dHdr - 1: dNoteCol = 2
        If dNoteRow < 1 Then dNoteRow = 1
    End If

    'optional search filters box
    Set f = ws.Range(ws.Cells(1, 1), ws.Cells(dHdr, 14)).Find(What:="SEARCH FILTERS", LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False)
    If Not f Is Nothing Then
        If LCase$(Trim$(Txt(ws.Cells(f.Row + 1, f.Column).Value2))) = "case" Then
            dFilt = True
            dFiltRow = f.Row
            dFiltCol = f.Column
        End If
    End If
    LoadLayout = True
End Function

'Header values: 0 Claim Type, 1 Client, 2 Customer, 3 Customer Ref, 4 Client Ref #, 5 Claim #, 6 Claim Date,
'7 Claim Amt, 8 Admin Fee $, 9 Admin Fee %, 10 Admin Flat Fee
Private Function InfoCell(ByVal ws As Worksheet, ByVal idx As Long) As Range
    If dInfoRow > 0 Then Set InfoCell = ws.Cells(dInfoRow + idx, dInfoCol)
End Function

Private Function InfoText(ByVal ws As Worksheet, ByVal idx As Long) As String
    If dInfoRow > 0 Then InfoText = Txt(ws.Cells(dInfoRow + idx, dInfoCol).Value2)
End Function

Private Function NoteCell(ByVal ws As Worksheet) As Range
    Set NoteCell = ws.Cells(dNoteRow, dNoteCol)
End Function

Private Sub SetNote(ByVal ws As Worksheet, ByVal msg As String)
    Dim s As String
    s = Trim$(msg)
    Do While LCase$(Left$(s, 5)) = "note:"
        s = Trim$(Mid$(s, 6))
    Loop
    If Len(s) > 0 Then
        NoteCell(ws).Value2 = "Note: " & s
    Else
        NoteCell(ws).ClearContents
    End If
End Sub

Private Function LastDataRow(ByVal ws As Worksheet) As Long
    Dim a As Long, b As Long
    a = LastRowOf(ws, cCase)
    b = LastRowOf(ws, cItem)
    If b > a Then a = b
    If a > dLast Then a = dLast
    LastDataRow = a
End Function

'=========================================================
' PER-LINE LOOKUPS (Case / Item / Store Code / PPG fields)
' editedCol = cCase or cItem when the user typed in that column, 0 for a full refresh.
'=========================================================
Public Function LookupRows(ByVal ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long, _
                           ByVal editedCol As Long) As Boolean
    Dim r As Long, caseV As String, itemV As String, info As Variant, store As String
    Dim clientTxt As String, custTxt As String, storeIn As String, pr As String, scnt As Long
    Dim nNotFound As Long, notFoundRows As String, nStoreNotFound As Long, nShared As Long

    On Error GoTo EH
    If Not LoadLayout(ws) Then Exit Function
    BuildIndexes
    mNotes = ""
    clientTxt = InfoText(ws, 1)
    custTxt = InfoText(ws, 2)

    For r = r1 To r2
        caseV = Txt(ws.Cells(r, cCase).Value2)
        itemV = Txt(ws.Cells(r, cItem).Value2)
        storeIn = StoreCode(Txt(ws.Cells(r, cStore).Value2))
        'Case and Item both emptied by the user: the line is cleared (the old Store Code must not bring them back)
        If (editedCol = cCase Or editedCol = cItem) And Len(caseV) = 0 And Len(itemV) = 0 Then storeIn = ""
        If Len(caseV) = 0 And Len(itemV) = 0 And Len(storeIn) = 0 Then
            ClearRowLookups ws, r
        Else
            'a Store Code entered by the user drives Case / Item (through APL RAW) when it was just edited, or when
            'the line has no Case and no Item
            If Len(storeIn) > 0 And (editedCol = cStore Or (Len(caseV) = 0 And Len(itemV) = 0)) Then
                If dStore.Exists(UCase$(storeIn)) Then
                    pr = CStr(dStore(UCase$(storeIn)))
                    scnt = dStoreCnt(UCase$(storeIn))
                    caseV = pr
                    itemV = ""
                    If scnt > 1 Then nShared = nShared + 1
                Else
                    nStoreNotFound = nStoreNotFound + 1
                End If
            End If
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
                If Len(caseV) > 0 Or Len(itemV) > 0 Then
                    nNotFound = nNotFound + 1
                    If nNotFound <= 3 Then notFoundRows = notFoundRows & IIf(Len(notFoundRows) > 0, ", ", "") & r
                End If
            End If

            store = ""
            If Len(caseV) > 0 Then
                If dApl.Exists(CodeKey(caseV)) Then store = CStr(dApl(CodeKey(caseV)))
            End If
            If Len(store) = 0 And Len(itemV) > 0 Then
                If dApl.Exists(CodeKey(itemV)) Then store = CStr(dApl(CodeKey(itemV)))
            End If
            If Len(store) = 0 Then store = storeIn
            PutText ws, r, cStore, store

            If Not ws.Cells(r, cPromo).HasFormula Then _
                ws.Cells(r, cPromo).Formula = "=IF(R" & r & "="""","""",R" & r & "-IF(N" & r & "="""",0,N" & r & "))"
            If Not ws.Cells(r, cTotal).HasFormula Then _
                ws.Cells(r, cTotal).Formula = "=IF(AND(J" & r & "="""",N" & r & "=""""),"""",(IF(J" & r & "="""","""",J" & r & ")*(SUM(K" & r & ":M" & r & ")))+IF(N" & r & "="""",0,N" & r & "))"
        End If
    Next r

    mNotes = ""
    If nNotFound > 0 Then
        mNotes = mNotes & nNotFound & " line(s) not found in PPG RAW (rows " & notFoundRows & IIf(nNotFound > 3, ", ...", "") & "). "
    End If
    If nStoreNotFound > 0 Then
        mNotes = mNotes & nStoreNotFound & " store code(s) not found in APL RAW. "
    End If
    If nShared > 0 Then
        mNotes = mNotes & nShared & " item/store code(s) shared by multiple cases. "
    End If

    If Len(Trim$(mNotes)) = 0 Then
        SetNote ws, "Lookups complete. All lines matched."
    Else
        SetNote ws, Trim$(mNotes)
    End If
    LookupRows = True
    Exit Function
EH:
    Ask "Lookup could not be completed." & vbCrLf & vbCrLf & Err.Description, vbCritical, "DBW Lookup"
End Function

'=========================================================
' WORKSHEET CHANGE HANDLER (called from the Dashboard sheet module)
'=========================================================
Public Sub HandleDashboardChange(ByVal ws As Worksheet, ByVal Target As Range)
    Dim rngRate As Range, rngCI As Range, rngD As Range, a As Range, sbCell As Range
    Dim r As Long, k As Long, pop As Long, warned As Boolean, edited As Long

    If Not LoadLayout(ws, True) Then Exit Sub

    '--- Sort By dropdown changed ---
    Set sbCell = SortByCell(ws)
    If Not sbCell Is Nothing Then
        If Not Intersect(Target, sbCell) Is Nothing Then
            SortAndNumberDashboard ws
            Exit Sub
        End If
    End If

    '--- only one rate field per line ---
    Set rngRate = Intersect(Target, ws.Range(ws.Cells(dFirst, cRate1), ws.Cells(dLast, cRate3)))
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

    '--- Client / Customer header cells must hold a sign-on from the mapping sheets ---
    CheckMappedCells ws, Target

    '--- Performance dates typed / pasted: look up the contract event of that line ---
    Set rngD = Intersect(Target, ws.Range(ws.Cells(dFirst, cStart), ws.Cells(dLast, cEnd)))
    If Not rngD Is Nothing Then
        If rngD.Areas.Count > 1 Then
            Ask "Paste the Performance dates as one block (one area) to search several lines at once.", vbInformation, "CONTRACT EVENT"
        ElseIf rngD.Rows.Count = 1 Then
            LookupContractEvent ws, rngD.Row
        Else
            BatchContractEvents ws, rngD.Row, rngD.Row + rngD.Rows.Count - 1
        End If
        SortAndNumberDashboard ws
    ElseIf Not rngRate Is Nothing Then
        'A rate typed / changed on a line that already has Case and both dates narrows the search to that rate
        If rngRate.Areas.Count = 1 And rngRate.Rows.Count > 1 Then
            BatchContractEvents ws, rngRate.Row, rngRate.Row + rngRate.Rows.Count - 1
            SortAndNumberDashboard ws
        ElseIf rngRate.Areas.Count = 1 And rngRate.Cells.Count = 1 Then
            r = rngRate.Row
            If Not IsEmpty(rngRate.Value2) And ToSerial(ws.Cells(r, cStart).Value2) > 0 And _
               ToSerial(ws.Cells(r, cEnd).Value2) > 0 And Len(Txt(ws.Cells(r, cCase).Value2)) > 0 Then
                LookupContractEvent ws, r
            End If
            SortAndNumberDashboard ws
        End If
    End If

    '--- Case / Item lookups ---
    Set rngCI = Intersect(Target, ws.Range(ws.Cells(dFirst, cCase), ws.Cells(dLast, cStore)))
    If Not rngCI Is Nothing Then
        For Each a In rngCI.Areas
            If a.Columns.Count = 1 And a.Column = cItem Then
                edited = cItem
            ElseIf a.Columns.Count = 1 And a.Column = cStore Then
                edited = cStore
            ElseIf a.Columns.Count = 1 Or Intersect(a, ws.Columns(cStore)) Is Nothing Then
                edited = cCase
            Else
                edited = 0     'a block that includes the Store Code column (e.g. pasted lines)
            End If
            LookupRows ws, a.Row, a.Row + a.Rows.Count - 1, edited
        Next a
        SortAndNumberDashboard ws
    End If
End Sub

'=========================================================
' CLIENT / CUSTOMER PICKER (sheets "Client Mapping" / "Customer Mapping")
' Selecting the Client or Customer value cell opens a type-ahead list (frmMappingPick). The list shows
' "NAME - SIGN-ON"; the cell receives the client_sign_on / customer_sign_on.
'=========================================================
'"Client" or "Customer" when Target is that value cell of the Dashboard header block, otherwise "".
Private Function MappingKind(ByVal ws As Worksheet, ByVal Target As Range) As String
    If Target.Row > 40 Then Exit Function
    If Target.Cells.Count > 1 Then
        'only a single merged cell qualifies; MergeArea cannot be read on an ordinary multi-cell selection
        If Not Target.Cells(1, 1).MergeCells Then Exit Function
        If Target.Cells(1, 1).MergeArea.Cells.Count <> Target.Cells.Count Then Exit Function
    End If
    If Not LoadLayout(ws, True) Then Exit Function
    If dInfoRow = 0 Then Exit Function
    If Target.Column <> dInfoCol Then Exit Function
    If Target.Row = dInfoRow + 1 Then
        MappingKind = "Client"
    ElseIf Target.Row = dInfoRow + 2 Then
        MappingKind = "Customer"
    End If
End Function

'Reads the mapping sheet. Returns the number of entries. keys(i) = Chr(1) & sign-on & Chr(1) & name & Chr(1) &
'master sign-on & Chr(1) & master name (upper case), so that "starts with" on any of the four is InStr(key, Chr(1) & text).
Private Function LoadMapping(ByVal kind As String, ByRef disp As Variant, ByRef code As Variant, ByRef keys As Variant) As Long
    Dim ws As Worksheet, p As String, cMS As Long, cMN As Long, cS As Long, cN As Long
    Dim vMS As Variant, vMN As Variant, vS As Variant, vN As Variant
    Dim lastR As Long, r As Long, n As Long, so As String, nm As String
    Dim d() As String, cd() As String, ky() As String

    p = LCase$(kind)
    Set ws = SheetByName(kind & " Mapping")
    If ws Is Nothing Then Err.Raise vbObjectError + 2040, "modDBW", "Sheet '" & kind & " Mapping' was not found."
    cMS = HeaderCol(ws, "master_" & p & "_sign_on")
    cMN = HeaderCol(ws, "master_" & p)
    cS = HeaderCol(ws, p & "_sign_on")
    cN = HeaderCol(ws, p)
    If cS = 0 Or cN = 0 Then
        Err.Raise vbObjectError + 2041, "modDBW", "Columns '" & p & "_sign_on' and '" & p & "' were not found in row 1 of sheet '" & ws.Name & "'."
    End If
    lastR = LastRowOf(ws, cS)
    If lastR < 2 Then Exit Function
    vS = ReadCol(ws, cS, 2, lastR)
    vN = ReadCol(ws, cN, 2, lastR)
    If cMS > 0 Then vMS = ReadCol(ws, cMS, 2, lastR)
    If cMN > 0 Then vMN = ReadCol(ws, cMN, 2, lastR)

    ReDim d(0 To lastR - 2): ReDim cd(0 To lastR - 2): ReDim ky(0 To lastR - 2)
    For r = 1 To lastR - 1
        so = Txt(vS(r, 1))
        If Len(so) > 0 Then
            nm = Txt(vN(r, 1))
            cd(n) = so
            If Len(nm) > 0 Then d(n) = nm & " - " & so Else d(n) = so
            ky(n) = Chr$(1) & UCase$(so) & Chr$(1) & UCase$(nm)
            If cMS > 0 Then ky(n) = ky(n) & Chr$(1) & UCase$(Txt(vMS(r, 1)))
            If cMN > 0 Then ky(n) = ky(n) & Chr$(1) & UCase$(Txt(vMN(r, 1)))
            n = n + 1
        End If
    Next r
    If n > 0 Then
        ReDim Preserve d(0 To n - 1): ReDim Preserve cd(0 To n - 1): ReDim Preserve ky(0 To n - 1)
        disp = d: code = cd: keys = ky
    End If
    LoadMapping = n
End Function

'The mapped sign-on equal to text (case-insensitive), or "" when text is not a sign-on of the mapping.
Public Function CanonMappedCode(ByVal kind As String, ByVal text As String) As String
    Dim disp As Variant, code As Variant, keys As Variant, n As Long, i As Long
    n = LoadMapping(kind, disp, code, keys)
    For i = 0 To n - 1
        If StrComp(code(i), Trim$(text), vbTextCompare) = 0 Then
            CanonMappedCode = code(i)
            Exit Function
        End If
    Next i
End Function

'Opens the picker; returns the chosen sign-on, or "" when cancelled.
Private Function PickMapping(ByVal kind As String, ByVal seed As String) As String
    Dim disp As Variant, code As Variant, keys As Variant, n As Long, f As frmMappingPick
    n = LoadMapping(kind, disp, code, keys)
    If n = 0 Then
        Ask "No " & LCase$(kind) & " was found in the '" & kind & " Mapping' sheet.", vbExclamation, "SELECT " & UCase$(kind)
        Exit Function
    End If
    Set f = New frmMappingPick
    f.Setup "Select " & kind, kind, disp, code, keys, n, seed
    f.Show
    PickMapping = f.Picked
    Unload f
End Function

'Dashboard SelectionChange: open the picker when the Client / Customer value cell is selected.
Public Sub HandleDashboardSelect(ByVal ws As Worksheet, ByVal Target As Range)
    Dim kind As String, s As String
    On Error GoTo EH
    'a line marked MULTIPLE POTENTIAL MATCH: clicking its Acosta / Customer / Client Event # opens the event list
    If Target.Cells.Count = 1 And Target.Column >= cAcosta And Target.Column <= cClientEvt Then
        If LoadLayout(ws, True) Then
            If Target.Row >= dFirst And Target.Row <= dLast Then
                If Txt(ws.Cells(Target.Row, cAcosta).Value2) = MULTI_MATCH_TXT Then
                    LookupContractEvent ws, Target.Row
                    Exit Sub
                End If
            End If
        End If
    End If
    kind = MappingKind(ws, Target)
    If Len(kind) = 0 Then Exit Sub
    s = PickMapping(kind, "")
    If Len(s) > 0 Then PutText ws, Target.Row, Target.Column, s
    Exit Sub
EH:
    Ask "The " & IIf(Len(kind) > 0, LCase$(kind) & " ", "") & "list could not be opened." & vbCrLf & vbCrLf & Err.Description, _
        vbCritical, "SELECT " & UCase$(kind)
End Sub

'=========================================================
' CONTRACT EVENT LOOKUP: Performance Start / End Date -> Contract Feeds RAW
' Candidates are the contract rows of the line's Case whose START ORDER - STOP ORDER range overlaps the
' entered dates widened by EVENT_WINDOW_DAYS on both sides. When the user entered a rate (Rate1 / Rate2 / Rate3) only rows
' with that RATE are listed. They are listed closest first and the user picks one; the picked RATE is written into the
' rate field the user used (Rate1 when none is filled).
'=========================================================
'Fills res(0..n-1, 0..6) = Event #, Customer Event, Client Event, Start Order, Stop Order, Rate, gap (days). Returns n.
Private Function FindContractEvents(ByVal caseCode As String, ByVal ds As Double, ByVal de As Double, _
                                    ByVal hasRate As Boolean, ByVal rateWanted As Double, ByRef res As Variant) As Long
    Dim ws As Worksheet, dSeen As Object, cands As Collection, rowsC As Collection
    Dim cEvt As Long, cSO As Long, cSTO As Long, cCli As Long, cCus As Long, cRate As Long
    Dim i As Long, k As Long, j As Long, n As Long, rr As Variant
    Dim key As String, ev As String, sig As String, rt As String
    Dim so As Double, st As Double, c As Variant, hdr As Variant, tmp As Variant, okR As Boolean, rv As Double
    Dim items() As Variant

    On Error GoTo EH
    EnsureContractIndex ws, cEvt, cSO, cSTO, cCli, cCus, cRate
    key = CodeKey(caseCode)
    If Not dCfRows.Exists(key) Then Exit Function
    Set dSeen = CreateObject("Scripting.Dictionary")
    Set cands = New Collection
    Set rowsC = dCfRows(key)
    For Each rr In rowsC
        so = ToSerial(ws.Cells(CLng(rr), cSO).Value2)
        st = ToSerial(ws.Cells(CLng(rr), cSTO).Value2)
        rv = NumVal(ws.Cells(CLng(rr), cRate).Value2, okR) 'only the rate rows (EVENT ITEM RATE), as in the contract validation
        If so > 0 And st > 0 And okR Then
            If so <= de + EVENT_WINDOW_DAYS And st >= ds - EVENT_WINDOW_DAYS And _
               (Not hasRate Or Abs(rv - rateWanted) < 0.005) Then
                ev = Txt(ws.Cells(CLng(rr), cEvt).Value2)
                rt = Txt(ws.Cells(CLng(rr), cRate).Value2)
                sig = ev & "|" & so & "|" & st & "|" & rt
                If Not dSeen.Exists(sig) Then
                    dSeen.Add sig, True
                    cands.Add Array(ev, Txt(ws.Cells(CLng(rr), cCus).Value2), Txt(ws.Cells(CLng(rr), cCli).Value2), so, st, rt)
                End If
            End If
        End If
    Next rr

    n = cands.Count
    If n = 0 Then Exit Function
    ReDim items(1 To n)
    For i = 1 To n
        c = cands(i)
        If dCfHdr.Exists(CStr(c(0))) Then
            hdr = dCfHdr(CStr(c(0)))
            If Len(CStr(hdr(0))) > 0 Then c(1) = hdr(0)
            If Len(CStr(hdr(2))) > 0 Then c(2) = hdr(2)
        End If
        items(i) = Array(c(0), c(1), c(2), c(3), c(4), c(5), Abs(ds - c(3)) + Abs(de - c(4)))
    Next i
    For i = 2 To n                       'closest first (insertion sort)
        tmp = items(i)
        j = i - 1
        Do While j >= 1
            If items(j)(6) <= tmp(6) Then Exit Do
            items(j + 1) = items(j)
            j = j - 1
        Loop
        items(j + 1) = tmp
    Next i
    ReDim res(0 To n - 1, 0 To 6)
    For i = 1 To n
        For k = 0 To 6
            res(i - 1, k) = items(i)(k)
        Next k
    Next i
    FindContractEvents = n
    Exit Function
EH:
    Err.Raise Err.Number, "FindContractEvents", Err.Description
End Function

'Contract Feeds RAW is very large (up to the full worksheet), so it is indexed once and re-used:
'dCfRows: CodeKey(CODE) -> Collection of sheet rows; dCfHdr: EVENT # -> Array(CUSTOMER EVENT, CLIENT EVENT) of the event header row.
'The index is rebuilt when the sheet changes (checked with a small stamp) and after IMPORT RAW DATA.
Private Sub EnsureContractIndex(ByRef ws As Worksheet, ByRef cEvt As Long, ByRef cSO As Long, ByRef cSTO As Long, _
                                ByRef cCli As Long, ByRef cCus As Long, ByRef cRate As Long)
    Const CHUNK As Long = 100000
    Dim cCode As Long, lastR As Long, k As Long, r1 As Long, r2 As Long, i As Long, stamp As String
    Dim aEvt As Variant, aCli As Variant, aCus As Variant, aCode As Variant
    Dim code As String, ev As String, cu As String, cl As String, key As String

    Set ws = SheetByName(CF_SHEET)
    If ws Is Nothing Then Err.Raise vbObjectError + 2020, "modDBW", "Sheet '" & CF_SHEET & "' was not found."
    cEvt = NeedCol(ws, "EVENT #")
    cSO = NeedCol(ws, "START ORDER")
    cSTO = NeedCol(ws, "STOP ORDER")
    cCli = NeedCol(ws, "CLIENT EVENT")
    cCus = NeedCol(ws, "CUSTOMER EVENT")
    cCode = NeedCol(ws, "CODE")
    cRate = NeedCol(ws, "RATE")

    lastR = LastRowOf(ws, cCode)
    k = LastRowOf(ws, cEvt): If k > lastR Then lastR = k
    stamp = lastR & "|" & Txt(ws.Cells(2, cEvt).Value2) & "|" & Txt(ws.Cells(lastR, cEvt).Value2) & "|" & _
            Txt(ws.Cells(lastR, cCode).Value2) & "|" & Txt(ws.Cells(lastR \ 2, cEvt).Value2) & "|" & Txt(ws.Cells(lastR \ 2, cCode).Value2)
    If Not dCfRows Is Nothing Then
        If stamp = mCfStamp Then Exit Sub
    End If

    Set dCfRows = CreateObject("Scripting.Dictionary")
    Set dCfHdr = CreateObject("Scripting.Dictionary")
    Set dCfCnt = CreateObject("Scripting.Dictionary")
    r1 = 2
    Do While r1 <= lastR
        r2 = r1 + CHUNK - 1
        If r2 > lastR Then r2 = lastR
        aEvt = ReadCol(ws, cEvt, r1, r2)
        aCli = ReadCol(ws, cCli, r1, r2)
        aCus = ReadCol(ws, cCus, r1, r2)
        aCode = ReadCol(ws, cCode, r1, r2)
        For i = 1 To r2 - r1 + 1
            ev = Txt(aEvt(i, 1))
            If Len(ev) > 0 Then
                cu = Txt(aCus(i, 1)): cl = Txt(aCli(i, 1))
                If Len(cu) > 0 Then TallyEventValue ev, 0, cu
                If Len(cl) > 0 Then TallyEventValue ev, 1, cl
            End If
            code = Txt(aCode(i, 1))
            If Len(code) > 0 Then
                key = CodeKey(code)
                If Not dCfRows.Exists(key) Then dCfRows.Add key, New Collection
                dCfRows(key).Add r1 + i - 1
            End If
        Next i
        Application.StatusBar = "Indexing Contract Feeds (first search only)... " & Format$(r2 / lastR, "0%")
        r1 = r2 + 1
    Loop
    Application.StatusBar = False
    Set dCfCnt = Nothing
    mCfStamp = stamp
End Sub

'The Customer Event / Client Event of an event are repeated on its header and item rows (and some rows carry a stray
'value), so the value used for an event is the one that appears most often. slot 0 = Customer Event, 1 = Client Event.
Private Sub TallyEventValue(ByVal ev As String, ByVal slot As Long, ByVal v As String)
    Dim k As String, n As Long, h As Variant
    k = ev & Chr$(1) & slot & Chr$(1) & v
    If dCfCnt.Exists(k) Then n = dCfCnt(k) + 1 Else n = 1
    dCfCnt(k) = n
    If dCfHdr.Exists(ev) Then h = dCfHdr(ev) Else h = Array("", 0, "", 0)
    If slot = 0 Then
        If n > h(1) Then h(0) = v: h(1) = n
    Else
        If n > h(3) Then h(2) = v: h(3) = n
    End If
    dCfHdr(ev) = h
End Sub

'Forget the Contract Feeds index (called after IMPORT RAW DATA).
Public Sub ResetContractIndex()
    Set dCfRows = Nothing
    Set dCfHdr = Nothing
    mCfStamp = ""
End Sub

'Looks up the contract events for line r (needs the Case and both Performance dates) and lets the user pick one.
Public Sub LookupContractEvent(ByVal ws As Worksheet, ByVal r As Long)
    Dim caseV As String, ds As Double, de As Double, t As Double, n As Long, ev As Variant
    Dim rows As Variant, i As Long, f As frmEventPick, k As Long, rng As String
    Dim c As Long, tc As Long, okN As Boolean, rn As Double, hasRate As Boolean, rateV As Double
    Dim rateTxt As String, widened As String

    On Error GoTo EH
    ds = ToSerial(ws.Cells(r, cStart).Value2)
    de = ToSerial(ws.Cells(r, cEnd).Value2)
    If ds = 0 Or de = 0 Then Exit Sub
    If de < ds Then t = ds: ds = de: de = t
    caseV = Txt(ws.Cells(r, cCase).Value2)
    rng = Format$(CDate(ds), "m/d/yyyy") & " - " & Format$(CDate(de), "m/d/yyyy")
    If Len(caseV) = 0 Then
        Ask "Row " & r & " has no Case, so the contract event cannot be searched." & vbCrLf & _
            "Enter the Case (or Item), then enter the Performance dates again.", vbInformation, "CONTRACT EVENT"
        Exit Sub
    End If

    LineRate ws, r, tc, hasRate, rateV
    If hasRate Then rateTxt = " and Rate " & Format$(rateV, "0.00##")
    widened = Format$(CDate(ds - EVENT_WINDOW_DAYS), "m/d/yyyy") & " - " & Format$(CDate(de + EVENT_WINDOW_DAYS), "m/d/yyyy")

    n = FindContractEvents(caseV, ds, de, hasRate, rateV, ev)
    If n = 0 Then
        Ask "No contract event found for Row " & r & " (Case " & caseV & rateTxt & ")." & vbCrLf & vbCrLf & _
            "Searched Contract Feeds RAW for " & widened & " - your dates " & rng & " plus " & EVENT_WINDOW_DAYS & _
            " days before and after." & vbCrLf & vbCrLf & "Check the Case, the dates and the rate.", vbInformation, "CONTRACT EVENT"
        Exit Sub
    End If

    If gTestMode Then
        k = 0
    Else
        ReDim rows(0 To n - 1, 0 To 5)
        For i = 0 To n - 1
            rows(i, 0) = CStr(ev(i, 0)): rows(i, 1) = BlankDash(CStr(ev(i, 1))): rows(i, 2) = BlankDash(CStr(ev(i, 2)))
            rows(i, 3) = Format$(CDate(ev(i, 3)), "m/d/yyyy"): rows(i, 4) = Format$(CDate(ev(i, 4)), "m/d/yyyy")
            rows(i, 5) = CStr(ev(i, 5))
        Next i
        Set f = New frmEventPick
        f.Setup "Choose the contract event - Row " & r & ", Case " & caseV, _
                "Row " & r & "  |  Case " & caseV & IIf(hasRate, "  |  Rate " & Format$(rateV, "0.00##"), "") & "  |  Dates " & rng & vbCrLf & _
                n & " matching contract record(s) in Contract Feeds RAW (dates widened by " & EVENT_WINDOW_DAYS & " days before and after: " & _
                widened & "). The closest to your dates is at the top." & vbCrLf & _
                "Click the event you want, then press Select (or double-click it).", rows
        f.Show
        k = f.Choice
        Unload f
        If k < 0 Then Exit Sub
    End If
    PutText ws, r, cAcosta, CStr(ev(k, 0))
    PutText ws, r, cCustEvt, CStr(ev(k, 1))
    PutText ws, r, cClientEvt, CStr(ev(k, 2))
    ws.Range(ws.Cells(r, cAcosta), ws.Cells(r, cClientEvt)).Interior.Pattern = xlNone
    ResetEventFmt ws, r
    PutPickedDates ws, r, CDbl(ev(k, 3)), CDbl(ev(k, 4))

    'The picked RATE goes into the rate field the user used (Rate1 / Rate2 / Rate3); Rate2 (Scan) when none is filled yet
    rn = NumVal(ev(k, 5), okN)
    If okN Then ws.Cells(r, tc).Value2 = rn
    Exit Sub
EH:
    Ask "The contract event lookup failed:" & vbCrLf & vbCrLf & Err.Description, vbCritical, "CONTRACT EVENT"
End Sub

'The picked contract event's START ORDER / STOP ORDER replace the Performance Start / End Date of the line.
Private Sub PutPickedDates(ByVal ws As Worksheet, ByVal r As Long, ByVal so As Double, ByVal st As Double)
    Dim c As Long, v As Double, nf As String
    For c = cStart To cEnd
        If c = cStart Then v = so Else v = st
        nf = ws.Cells(r, c).NumberFormat
        If nf = "General" Or nf = "@" Then ws.Cells(r, c).NumberFormat = "m/d/yyyy"
        ws.Cells(r, c).Value2 = v
    Next c
End Sub

Private Function BlankDash(ByVal s As String) As String
    If Len(s) = 0 Then BlankDash = "-" Else BlankDash = s
End Function

'Acosta Event # shows MULTIPLE POTENTIAL MATCH on one line of text across the orange cells; this puts the cell back to the
'format of its neighbour (Customer Event #) once the line is resolved.
Private Sub ResetEventFmt(ByVal ws As Worksheet, ByVal r As Long)
    With ws.Cells(r, cAcosta)
        .WrapText = ws.Cells(r, cCustEvt).WrapText
        .HorizontalAlignment = ws.Cells(r, cCustEvt).HorizontalAlignment
    End With
    ws.Rows(r).AutoFit
End Sub

'The rate field of line r that the user used (Rate1 when none is filled) and its value (a rate of 0 counts as no rate).
Private Sub LineRate(ByVal ws As Worksheet, ByVal r As Long, ByRef tc As Long, ByRef hasRate As Boolean, ByRef rateV As Double)
    Dim c As Long, rn As Double, okN As Boolean
    tc = cRate2                                   'Rate2/cs or Scan unless the user used another rate field
    hasRate = False
    rateV = 0
    For c = cRate3 To cRate1 Step -1
        If Not IsEmpty(ws.Cells(r, c).Value2) Then tc = c
    Next c
    rn = NumVal(ws.Cells(r, tc).Value2, okN)
    If okN And rn <> 0 Then hasRate = True: rateV = rn
End Sub

'Pasted lines: looks up every line rFirst..rLast that has a Case and both Performance dates.
'  one match      -> Acosta / Customer / Client Event # are filled (and the RATE goes into the rate field)
'  several matches -> Acosta Event # alone shows MULTIPLE POTENTIAL MATCH, F:H light orange; clicking F:H opens the list
'  no match       -> the line is left as it is
Public Sub BatchContractEvents(ByVal ws As Worksheet, ByVal rFirst As Long, ByVal rLast As Long)
    Dim r As Long, ds As Double, de As Double, t As Double, caseV As String, n As Long, ev As Variant
    Dim tc As Long, hasRate As Boolean, rateV As Double, rn As Double, okN As Boolean
    Dim nOne As Long, nMulti As Long, nNone As Long, nSkip As Long, noneRows As String, nNoneShown As Long
    Dim multiRows As String, nMultiShown As Long
    Dim rngF As Range, msg As String, nDated As Long

    On Error GoTo EH
    For r = rFirst To rLast
        ds = ToSerial(ws.Cells(r, cStart).Value2)
        de = ToSerial(ws.Cells(r, cEnd).Value2)
        caseV = Txt(ws.Cells(r, cCase).Value2)
        If ds > 0 Or de > 0 Then nDated = nDated + 1
        If ds = 0 Or de = 0 Or Len(caseV) = 0 Then
            nSkip = nSkip + 1
        Else
            If de < ds Then t = ds: ds = de: de = t
            LineRate ws, r, tc, hasRate, rateV
            n = FindContractEvents(caseV, ds, de, hasRate, rateV, ev)
            Set rngF = ws.Range(ws.Cells(r, cAcosta), ws.Cells(r, cClientEvt))
            Select Case n
                Case 0
                    nNone = nNone + 1
                    If nNoneShown < 10 Then noneRows = noneRows & IIf(Len(noneRows) > 0, ", ", "") & r: nNoneShown = nNoneShown + 1
                    If Txt(ws.Cells(r, cAcosta).Value2) = MULTI_MATCH_TXT Then
                        rngF.ClearContents
                        rngF.Interior.Pattern = xlNone
                        ResetEventFmt ws, r
                    End If
                Case 1
                    nOne = nOne + 1
                    PutText ws, r, cAcosta, CStr(ev(0, 0))
                    PutText ws, r, cCustEvt, CStr(ev(0, 1))
                    PutText ws, r, cClientEvt, CStr(ev(0, 2))
                    rngF.Interior.Pattern = xlNone
                    ResetEventFmt ws, r
                    PutPickedDates ws, r, CDbl(ev(0, 3)), CDbl(ev(0, 4))
                    rn = NumVal(ev(0, 5), okN)
                    If okN Then ws.Cells(r, tc).Value2 = rn
                Case Else
                    nMulti = nMulti + 1
                    If nMultiShown < 10 Then multiRows = multiRows & IIf(Len(multiRows) > 0, ", ", "") & r: nMultiShown = nMultiShown + 1
                    rngF.ClearContents
                    With ws.Cells(r, cAcosta)       'the text sits in this one cell and runs across the empty orange cells next to it
                        .NumberFormat = "@"
                        .WrapText = False
                        .HorizontalAlignment = xlLeft
                        .Value2 = MULTI_MATCH_TXT
                    End With
                    rngF.Interior.Color = RGB(248, 203, 173)
                    ws.Rows(r).AutoFit
            End Select
        End If
    Next r
    If nDated = 0 Then Exit Sub                   'e.g. dates deleted: nothing to report

    Dim icOk As String, icWarn As String, icInfo As String
    icOk = ChrW(10003): icWarn = ChrW(9888): icInfo = ChrW(8505)          'check mark, warning sign, information symbol
    msg = "Contract event search finished: " & (rLast - rFirst + 1) & " line(s) checked." & vbCrLf & vbCrLf & _
          icOk & "  " & nOne & " line(s) matched and filled in automatically." & vbCrLf & vbCrLf & _
          icWarn & "  " & nMulti & " line(s) have multiple possible matches"
    If nMulti > 0 Then msg = msg & " (rows " & multiRows & IIf(nMulti > nMultiShown, ", ...", "") & ")." & vbCrLf & _
          "       - These rows are highlighted in orange." & vbCrLf & _
          "       - Click an orange cell to review the available matches and select the correct event." Else msg = msg & "."
    msg = msg & vbCrLf & vbCrLf & icInfo & "  " & nNone & " line(s) had no matching contract event"
    If nNone > 0 Then msg = msg & " (rows " & noneRows & IIf(nNone > nNoneShown, ", ...", "") & ")." & vbCrLf & _
          "       - Check the Case, the dates (searched +/- " & EVENT_WINDOW_DAYS & " days) and the rate." Else msg = msg & "."
    If nSkip > 0 Then msg = msg & vbCrLf & vbCrLf & icInfo & "  " & nSkip & " line(s) skipped - the Case or a Performance date is missing."
    Ask msg, vbInformation, "CONTRACT EVENT"
    Exit Sub
EH:
    Ask "The contract event lookup failed:" & vbCrLf & vbCrLf & Err.Description, vbCritical, "CONTRACT EVENT"
End Sub


'Dashboard Change: a typed Client / Customer must be a sign-on of the mapping; otherwise the picker opens
'with the typed text as the search, and the cell is cleared when nothing is chosen.
Private Sub CheckMappedCells(ByVal ws As Worksheet, ByVal Target As Range)
    Dim k As Long, kind As String, cell As Range, s As String, fixed As String
    On Error GoTo EH
    For k = 1 To 2
        Set cell = InfoCell(ws, k)
        If Not cell Is Nothing Then
            If Not Intersect(Target, cell) Is Nothing Then
                If k = 1 Then kind = "Client" Else kind = "Customer"
                s = Txt(cell.Value2)
                If Len(s) > 0 Then
                    fixed = CanonMappedCode(kind, s)
                    If Len(fixed) = 0 Then fixed = PickMapping(kind, s)
                    If Len(fixed) > 0 Then PutText ws, cell.Row, cell.Column, fixed Else cell.ClearContents
                End If
            End If
        End If
    Next k
    Exit Sub
EH:
    Ask "The " & LCase$(kind) & " could not be checked against the mapping." & vbCrLf & vbCrLf & Err.Description, vbCritical, "SELECT " & UCase$(kind)
End Sub

'=========================================================
' DASHBOARD SETUP: text formats, one-rate validation, grey-out, formulas, totals
'=========================================================
Public Sub SetupDashboard()
    Dim ws As Worksheet, prevWs As Object, c As Long, f As String, cf As String
    Dim oEvt As Boolean, tc As Variant, rr As String

    Set ws = SheetByName(DASH_SHEET)
    If ws Is Nothing Then Exit Sub
    If Not LoadLayout(ws) Then Exit Sub
    oEvt = Application.EnableEvents
    Application.EnableEvents = False
    On Error GoTo EH

    If dFilt Then ws.Range(ws.Cells(dFiltRow + 1, dFiltCol + 1), ws.Cells(dFiltRow + 2, dFiltCol + 1)).NumberFormat = "@"
    ws.Range(ws.Cells(dFirst, cClient), ws.Cells(dLast, cStore)).NumberFormat = "@"
    ws.Range(ws.Cells(dFirst, cAcosta), ws.Cells(dLast, cClientEvt)).NumberFormat = "@"
    ws.Range(ws.Cells(dFirst, cClaimLine), ws.Cells(dLast, cClaimLine)).NumberFormat = "@"
    ws.Range(ws.Cells(dFirst, cDesc), ws.Cells(dLast, cDBWGrp)).NumberFormat = "@"

    'Promotion Total and Total formulas on every line
    rr = CStr(dFirst)
    ws.Range(ws.Cells(dFirst, cPromo), ws.Cells(dLast, cPromo)).Formula = "=IF(R" & rr & "="""","""",R" & rr & "-IF(N" & rr & "="""",0,N" & rr & "))"
    ws.Range(ws.Cells(dFirst, cTotal), ws.Cells(dLast, cTotal)).Formula = "=IF(AND(J" & rr & "="""",N" & rr & "=""""),"""",(IF(J" & rr & "="""","""",J" & rr & ")*(SUM(K" & rr & ":M" & rr & ")))+IF(N" & rr & "="""",0,N" & rr & "))"

    'light red line when the Case / Item was not found in PPG RAW; the Units / Rate / Admin Fee columns (J:N) are left out
    ws.Range(ws.Cells(dFirst, cClient), ws.Cells(dLast, cDBWGrp)).FormatConditions.Delete
    For Each tc In Array(ws.Range(ws.Cells(dFirst, cClient), ws.Cells(dLast, cClaimLine)), _
                         ws.Range(ws.Cells(dFirst, cStart), ws.Cells(dLast, cDBWGrp)))
        tc.FormatConditions.Add(Type:=xlExpression, Formula1:="=$S" & rr & "=""NOT FOUND IN PPG""").Interior.Color = RGB(255, 199, 206)
    Next tc

    Set prevWs = ActiveSheet
    ws.Activate
    'remove old rate validation / grey-out (also any left over from a previous layout) above and below the table
    With ws.Range(ws.Cells(1, cRate1), ws.Cells(dLast + 50, cRate3))
        .FormatConditions.Delete
    End With
    On Error Resume Next
    ws.Range(ws.Cells(1, cRate1), ws.Cells(dFirst - 1, cRate3)).Validation.Delete
    On Error GoTo EH
    For c = cRate1 To cRate3
        Select Case c
            Case cRate1
                f = "=COUNT($L" & rr & ":$M" & rr & ")=0": cf = "=COUNT($L" & rr & ":$M" & rr & ")>0"
            Case cRate2
                f = "=COUNT($K" & rr & ",$M" & rr & ")=0": cf = "=COUNT($K" & rr & ",$M" & rr & ")>0"
            Case Else
                f = "=COUNT($K" & rr & ":$L" & rr & ")=0": cf = "=COUNT($K" & rr & ":$L" & rr & ")>0"
        End Select
        ws.Cells(dFirst, c).Select
        With ws.Range(ws.Cells(dFirst, c), ws.Cells(dLast, c))
            .Validation.Delete
            .Validation.Add Type:=xlValidateCustom, AlertStyle:=xlValidAlertStop, Formula1:=f
            .Validation.IgnoreBlank = True
            .Validation.ErrorTitle = "One rate only"
            .Validation.ErrorMessage = "Only one rate field (Rate1, Rate2 or Rate3) can be populated per line. Clear the other rate first."
            With .FormatConditions.Add(Type:=xlExpression, Formula1:=cf)
                .Interior.Color = RGB(166, 166, 166)
            End With
        End With
    Next c
    ws.Cells(dFirst, cCase).Select
    If Not prevWs Is Nothing Then prevWs.Activate

    'Claim Type dropdown
    If dInfoRow > 0 Then
        With InfoCell(ws, 0).Validation
            .Delete
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
                 Formula1:="ATB,Customer Check Request,Client Deduction Notice,Customer Invoice,POST AUDIT,Spoils/Unsaleables"
            .IgnoreBlank = True
            .InCellDropdown = True
            .ErrorTitle = "Claim Type"
            .ErrorMessage = "Select a Claim Type from the list."
        End With
    End If
    'Sort By dropdown (the options are listed on the hidden sheet "Sort Options" because they contain commas)
    Dim soWs As Worksheet, sbCell As Range, opts As Variant, oi As Long
    Set sbCell = SortByCell(ws)
    If Not sbCell Is Nothing Then
        opts = Array("PPG Group", "PPG Group, Acosta Event, Rate", "PPG Group, Customer Event, Rate", "PPG Group, Client Event, Rate", _
                     "DBW Group", "DBW Group, Acosta Event, Rate", "DBW Group, Customer Event, Rate", "DBW Group, Client Event, Rate")
        Set soWs = SheetByName("Sort Options")
        If soWs Is Nothing Then
            Set prevWs = ActiveSheet
            Set soWs = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
            soWs.Name = "Sort Options"
            If Not prevWs Is Nothing Then prevWs.Activate
        End If
        For oi = 0 To UBound(opts)
            soWs.Cells(oi + 1, 1).Value2 = opts(oi)
        Next oi
        soWs.Visible = xlSheetHidden
        With sbCell.Validation
            .Delete
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="='Sort Options'!$A$1:$A$8"
            .IgnoreBlank = True
            .InCellDropdown = True
            .ErrorTitle = "Sort By"
            .ErrorMessage = "Select a Sort By option from the list."
        End With
    End If



    For Each tc In Array("J", "N", "Q", "R")
        ws.Range(tc & dTotal).Formula = "=SUM(" & tc & dFirst & ":" & tc & dLast & ")"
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
    Dim rIn As Long, cIn As Long, cOut As Long

    Set ws = SheetByName(DASH_SHEET)
    If Not LoadLayout(ws) Then Exit Sub
    If Not dFilt Then
        Ask "There is no SEARCH FILTERS box on the Dashboard, so there is nothing to search." & vbCrLf & _
            "Enter the Case or Item directly in the DBW table instead.", vbInformation, "SEARCH"
        Exit Sub
    End If
    rIn = dFiltRow + 1: cIn = dFiltCol + 1: cOut = dFiltCol + 3
    caseV = Txt(ws.Cells(rIn, cIn).Value2)
    itemV = Txt(ws.Cells(rIn + 1, cIn).Value2)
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
    ws.Range(ws.Cells(rIn, cIn), ws.Cells(rIn + 1, cIn)).NumberFormat = "@"
    ws.Cells(rIn, cIn).Value2 = caseV
    ws.Cells(rIn + 1, cIn).Value2 = itemV
    ws.Range(ws.Cells(rIn, cOut), ws.Cells(rIn + 4, cOut)).ClearContents

    If Len(caseV) > 0 And dPpg.Exists(CodeKey(caseV)) Then
        info = dPpg(CodeKey(caseV))
        ws.Cells(rIn, cOut).Value2 = info(0)
        ws.Cells(rIn + 1, cOut).Value2 = info(2)
        ws.Cells(rIn + 2, cOut).Value2 = SizeOf(CStr(info(1)))
        ws.Cells(rIn + 3, cOut).Value2 = info(3)
        ws.Cells(rIn + 4, cOut).Value2 = info(4)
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
' BUTTON next to Sort By: clears only the Sort By dropdown value (not the rest of the Dashboard)
'=========================================================
Public Sub ClearSortBy()
    Dim ws As Worksheet, cell As Range
    Set ws = SheetByName(DASH_SHEET)
    If ws Is Nothing Then Exit Sub
    If Not LoadLayout(ws) Then Exit Sub
    Set cell = SortByCell(ws)
    If cell Is Nothing Then Exit Sub
    cell.MergeArea.ClearContents
    SortAndNumberDashboard ws
End Sub


'=========================================================
' BUTTON: CLEAR  (inputs and lookups only; the Total / Promotion Total formulas are kept)
'=========================================================
Public Sub ClearDashboard()
    Dim ws As Worksheet, i As Long, oAlerts As Boolean
    Set ws = SheetByName(DASH_SHEET)
    If Not LoadLayout(ws) Then Exit Sub
    If Ask("Clear the search filters, all DBW lines and the generated DBW sheet(s)?", vbQuestion + vbYesNo + vbDefaultButton2, "CLEAR") <> vbYes Then Exit Sub
    On Error GoTo EH
    SetBusy True
    'remove the generated DBW sheets ("DBW" or "DBW <claim #>")
    oAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    For i = ThisWorkbook.Worksheets.Count To 1 Step -1
        With ThisWorkbook.Worksheets(i)
            If Left$(.Name, 3) = "DBW" Then
                If Len(.Name) = 3 Or Mid$(.Name, 4, 1) = " " Then .Delete
            End If
        End With
    Next i
    Application.DisplayAlerts = oAlerts
    If dFilt Then
        ws.Range(ws.Cells(dFiltRow + 1, dFiltCol + 1), ws.Cells(dFiltRow + 2, dFiltCol + 1)).ClearContents
        ws.Range(ws.Cells(dFiltRow + 1, dFiltCol + 3), ws.Cells(dFiltRow + 5, dFiltCol + 3)).ClearContents
    End If
    ws.Range(ws.Cells(dFirst, 1), ws.Cells(dLast, cEnd)).ClearContents
    ws.Range(ws.Cells(dFirst, cDesc), ws.Cells(dLast, cDBWGrp)).ClearContents
    ws.Range(ws.Cells(dFirst, cAcosta), ws.Cells(dLast, cClientEvt)).Interior.Pattern = xlNone
    With ws.Range(ws.Cells(dFirst, cAcosta), ws.Cells(dLast, cAcosta))   'undo the one-line MULTIPLE POTENTIAL MATCH format
        .WrapText = ws.Cells(dFirst, cCustEvt).WrapText
        .HorizontalAlignment = ws.Cells(dFirst, cCustEvt).HorizontalAlignment
    End With

    SetNote ws, ""
    SetBusy False
    Exit Sub
EH:
    Application.DisplayAlerts = oAlerts
    SetBusy False
    Ask "Clear failed: " & Err.Description, vbCritical, "CLEAR"
End Sub

'=========================================================
' BUTTON: REFRESH
'=========================================================
Public Sub RefreshDashboard()
    Dim ws As Worksheet, lastR As Long
    Set ws = SheetByName(DASH_SHEET)
    If Not LoadLayout(ws) Then Exit Sub
    On Error GoTo EH
    SetBusy True
    SetupDashboard
    lastR = LastDataRow(ws)
    If lastR >= dFirst Then
        LookupRows ws, dFirst, lastR, 0
        SortAndNumberDashboard ws
    End If
    SetBusy False
    If dFilt Then
        If Len(Txt(ws.Cells(dFiltRow + 1, dFiltCol + 1).Value2)) > 0 Or Len(Txt(ws.Cells(dFiltRow + 2, dFiltCol + 1).Value2)) > 0 Then SearchProduct
    End If
    Exit Sub
EH:
    SetBusy False
    Ask "Refresh failed: " & Err.Description, vbCritical, "REFRESH"
End Sub

'=========================================================
' BUTTON: IMPORT RAW DATA
'=========================================================
Public Sub ImportRawData()
    Dim titles As Variant, targets As Variant, pick(0 To 2) As Boolean
    Dim i As Long, fn As Variant, done As String, failed As String, frm As frmImportPick

    titles = Array("Contract Feeds", "APL Report", "PPG Report (Product Data)")
    targets = Array(CF_SHEET, APL_SHEET, PPG_SHEET)
    On Error GoTo EH
    If gTestMode Then
        pick(0) = True: pick(1) = True: pick(2) = True
    Else
        Set frm = New frmImportPick
        frm.Show
        If Not frm.Confirmed Then Unload frm: Exit Sub
        pick(0) = frm.DoCF: pick(1) = frm.DoAPL: pick(2) = frm.DoPPG
        Unload frm
    End If
    If Not (pick(0) Or pick(1) Or pick(2)) Then
        Ask "No sheet was ticked. Nothing was changed.", vbInformation, "IMPORT RAW DATA"
        Exit Sub
    End If
    For i = 0 To 2
        If pick(i) Then
            If gTestMode Then
                fn = False
            Else
                fn = Application.GetOpenFilename("Excel files (*.xlsx;*.xlsm;*.xls;*.xlsb),*.xlsx;*.xlsm;*.xls;*.xlsb", , _
                    "Select the " & titles(i) & " file for " & targets(i) & " (Cancel = keep the current data)")
            End If
            If VarType(fn) <> vbBoolean Then
                On Error Resume Next
                ImportOne CStr(fn), CStr(targets(i))
                If Err.Number <> 0 Then
                    failed = failed & vbCrLf & " - " & targets(i) & ": " & Err.Description
                    Err.Clear
                Else
                    ResetContractIndex
                    done = done & vbCrLf & " - " & targets(i)
                End If
                On Error GoTo EH
            End If
        End If
    Next i
    If Len(done) > 0 Or Len(failed) > 0 Then
        Dim sm As String
        If Len(done) > 0 Then sm = "Imported:" & done
        If Len(failed) > 0 Then
            If Len(sm) > 0 Then sm = sm & vbCrLf & vbCrLf
            sm = sm & "NOT imported (current data was kept):" & failed
        End If
        Ask sm, IIf(Len(failed) > 0, vbExclamation, vbInformation), "IMPORT RAW DATA"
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
    Dim wb As Workbook, src As Worksheet, dest As Worksheet, lr As Long, lc As Long
    Dim oAlerts As Boolean

    Set dest = SheetByName(sheetName)
    If dest Is Nothing Then Err.Raise vbObjectError + 2010, "modDBW", "Sheet '" & sheetName & "' was not found."
    oAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False
    Set wb = Workbooks.Open(filePath, UpdateLinks:=0, ReadOnly:=True)
    On Error GoTo EH
    Set src = wb.Worksheets(1)
    If src.AutoFilterMode Then
        If src.FilterMode Then src.ShowAllData
    End If
    lr = src.UsedRange.Row + src.UsedRange.Rows.Count - 1
    lc = src.UsedRange.Column + src.UsedRange.Columns.Count - 1
    If lr < 1 Or Application.WorksheetFunction.CountA(src.UsedRange) = 0 Then Err.Raise vbObjectError + 2011, "modDBW", "The selected file is empty."

    'Check the headers (row 1) BEFORE touching the target sheet, so a wrong file changes nothing
    Dim req As Variant, k As Long, missing As String, hv As Variant, hc As Long, found As Boolean
    Select Case sheetName
        Case PPG_SHEET
            req = Array("Product", "Description", "Packed Size", "Pack", "P-Group Description", "Item UPC", "DBW-Group Description")
        Case APL_SHEET
            req = Array("Product", "Customer Prod. Code 1")
        Case CF_SHEET
            req = Array("EVENT #", "START ORDER", "STOP ORDER", "CLIENT EVENT", "CUSTOMER EVENT", "CODE", "RATE")
    End Select
    hv = src.Range(src.Cells(1, 1), src.Cells(1, 100)).Value2
    For k = LBound(req) To UBound(req)
        found = False
        For hc = 1 To 100
            If StrComp(Txt(hv(1, hc)), CStr(req(k)), vbTextCompare) = 0 Then found = True: Exit For
        Next hc
        If Not found Then missing = missing & IIf(Len(missing) > 0, ", ", "") & req(k)
    Next k
    If Len(missing) > 0 Then _
        Err.Raise vbObjectError + 2013, "modDBW", "this is not the right file for " & sheetName & " (missing column(s): " & missing & ")."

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

'Reads the Sort By dropdown on the Dashboard (default "PPG Group") and returns the option text.
'grpDBW = group by DBW-Group Description; subCol = 1/2/3 sub-groups by Acosta / Customer / Client Event #; useRate sorts by rate.
Private Function ParseSortBy(ByVal ws As Worksheet, ByRef grpDBW As Boolean, ByRef subCol As Long, _
                             ByRef subName As String, ByRef useRate As Boolean) As String
    Dim cell As Range, s As String
    Set cell = SortByCell(ws)
    If Not cell Is Nothing Then s = Trim$(Txt(cell.Value2))
    If Len(s) = 0 Then s = "PPG Group"
    grpDBW = (UCase$(Left$(s, 3)) = "DBW" Or UCase$(Left$(s, 3)) = "DWB")
    subCol = 0: subName = ""
    If InStr(1, s, "Acosta", vbTextCompare) > 0 Then
        subCol = 1: subName = "Acosta Event"
    ElseIf InStr(1, s, "Customer", vbTextCompare) > 0 Then
        subCol = 2: subName = "Customer Event"
    ElseIf InStr(1, s, "Client", vbTextCompare) > 0 Then
        subCol = 3: subName = "Client Event"
    End If
    useRate = (InStr(1, s, "Rate", vbTextCompare) > 0)
    ParseSortBy = s
End Function

'The cell to the right of the "Sort By:" label on the Dashboard header area (nothing when the label is not found).
Private Function SortByCell(ByVal ws As Worksheet) As Range
    Dim f As Range
    Set f = ws.Range(ws.Cells(1, 1), ws.Cells(dHdr, 30)).Find("Sort By:", LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False)
    If Not f Is Nothing Then Set SortByCell = ws.Cells(f.Row, f.Column + 1)
End Function

Private Function RateKey(ByVal has As Boolean, ByVal d As Double) As String
    If has Then RateKey = Format$(d, "0000000000.000000") Else RateKey = "~"
End Function

Private Function PadKey(ByVal s As String) As String
    PadKey = Right$(Space$(20) & UCase$(Trim$(s)), 20)
End Function

'=========================================================
' SORT DASHBOARD AND ASSIGN CLAIM LINE #
' Sorts table rows in-place based on the selected "Sort By:" option and assigns Claim Line # (Column I).
' Incomplete / "NOT FOUND IN PPG" lines are placed at the bottom and share the final Claim Line #.
'=========================================================
Public Sub SortAndNumberDashboard(ByVal ws As Worksheet)
    Dim lastR As Long, n As Long, i As Long, j As Long, k As Long, r As Long, c As Long
    Dim v As Variant, rowIdx() As Long, ord() As Long, keys() As String
    Dim grpDBW As Boolean, subCol As Long, subName As String, useRate As Boolean, sortOpt As String
    Dim pGroup As String, dbwGroup As String, primaryGrp As String, desc As String, evtTxt As String
    Dim hasRate As Boolean, rateVal As Double, isNotFound As Boolean, isIncomplete As Boolean
    Dim isInc() As Boolean, grpKey() As String, claimNo() As Long
    Dim curClaimNo As Long, lastKey As String, incClaimNo As Long
    Dim sortedV() As Variant, d As Double, ok As Boolean
    Dim oEvt As Boolean, oScrn As Boolean
    Dim orangeRows() As Boolean, origIdx As Long, gKey As String

    On Error GoTo EH
    If Not LoadLayout(ws, True) Then Exit Sub
    lastR = LastDataRow(ws)
    If lastR < dFirst Then
        ws.Range(ws.Cells(dFirst, cClaimLine), ws.Cells(dLast, cClaimLine)).ClearContents
        Exit Sub
    End If

    'Collect active lines
    ReDim rowIdx(1 To lastR - dFirst + 1)
    For r = dFirst To lastR
        If Len(Txt(ws.Cells(r, cCase).Value2)) > 0 Or Len(Txt(ws.Cells(r, cItem).Value2)) > 0 _
           Or Len(Txt(ws.Cells(r, cStore).Value2)) > 0 Or Len(Txt(ws.Cells(r, cDesc).Value2)) > 0 Then
            n = n + 1
            rowIdx(n) = r
        End If
    Next r

    If n = 0 Then
        ws.Range(ws.Cells(dFirst, cClaimLine), ws.Cells(dLast, cClaimLine)).ClearContents
        Exit Sub
    End If

    v = ws.Range(ws.Cells(dFirst, 1), ws.Cells(lastR, cDBWGrp)).Value2
    sortOpt = ParseSortBy(ws, grpDBW, subCol, subName, useRate)

    ReDim keys(1 To n): ReDim ord(1 To n): ReDim isInc(1 To n)
    ReDim grpKey(1 To n): ReDim claimNo(1 To n): ReDim orangeRows(1 To n)

    For i = 1 To n
        r = rowIdx(i) - dFirst + 1
        ord(i) = i

        pGroup = Txt(v(r, cPGrp))
        dbwGroup = Txt(v(r, cDBWGrp))
        desc = Txt(v(r, cDesc))

        If grpDBW Then
            primaryGrp = dbwGroup
            If Len(primaryGrp) = 0 Then primaryGrp = pGroup
        Else
            primaryGrp = pGroup
            If Len(primaryGrp) = 0 Then primaryGrp = dbwGroup
        End If

        If subCol = 1 Then
            evtTxt = Txt(v(r, cAcosta))
        ElseIf subCol = 2 Then
            evtTxt = Txt(v(r, cCustEvt))
        ElseIf subCol = 3 Then
            evtTxt = Txt(v(r, cClientEvt))
        Else
            evtTxt = ""
        End If

        hasRate = False
        rateVal = 0
        For c = cRate3 To cRate1 Step -1
            d = NumVal(v(r, c), ok)
            If ok And d <> 0 Then
                hasRate = True
                rateVal = d
            End If
        Next c

        If Txt(v(r, cAcosta)) = MULTI_MATCH_TXT Then orangeRows(i) = True

        isNotFound = (StrComp(desc, "NOT FOUND IN PPG", vbTextCompare) = 0) Or (Len(primaryGrp) = 0)
        isIncomplete = isNotFound

        If Not isIncomplete Then
            If subCol > 0 Then
                If Len(evtTxt) = 0 Or evtTxt = "-" Or evtTxt = MULTI_MATCH_TXT Then
                    isIncomplete = True
                End If
            End If
            If useRate Then
                If Not hasRate Or rateVal <= 0 Then
                    isIncomplete = True
                End If
            End If
        End If

        isInc(i) = isIncomplete

        If isIncomplete Then
            keys(i) = "ZZZ_" & Chr$(1) & Format$(i, "000000")
            grpKey(i) = "INCOMPLETE"
        Else
            keys(i) = "AAA_" & Chr$(1) & UCase$(primaryGrp) & Chr$(1)
            If subCol > 0 Then keys(i) = keys(i) & PadKey(evtTxt) & Chr$(1)
            If useRate Then keys(i) = keys(i) & RateKey(hasRate, rateVal) & Chr$(1)
            keys(i) = keys(i) & PadKey(Txt(v(r, cCase))) & Chr$(1) & Format$(i, "000000")

            gKey = UCase$(primaryGrp)
            If subCol > 0 Then gKey = gKey & "|" & UCase$(evtTxt)
            If useRate Then gKey = gKey & "|" & Format$(rateVal, "0.000000")
            grpKey(i) = gKey
        End If
    Next i

    If n > 1 Then SortKeys keys, ord, 1, n

    'Calculate Claim Line #
    curClaimNo = 0
    lastKey = ""
    incClaimNo = 0

    For j = 1 To n
        origIdx = ord(j)
        If Not isInc(origIdx) Then
            If grpKey(origIdx) <> lastKey Then
                curClaimNo = curClaimNo + 1
                lastKey = grpKey(origIdx)
            End If
            claimNo(origIdx) = curClaimNo
        End If
    Next j

    For j = 1 To n
        origIdx = ord(j)
        If isInc(origIdx) Then
            If incClaimNo = 0 Then
                incClaimNo = curClaimNo + 1
            End If
            claimNo(origIdx) = incClaimNo
        End If
    Next j

    'Build sorted 2D array
    ReDim sortedV(1 To n, 1 To cDBWGrp)
    For j = 1 To n
        origIdx = ord(j)
        r = rowIdx(origIdx) - dFirst + 1
        For c = 1 To cDBWGrp
            If c = cClaimLine Then
                sortedV(j, c) = claimNo(origIdx)
            ElseIf c = cPromo Or c = cTotal Then
                sortedV(j, c) = Empty
            Else
                sortedV(j, c) = v(r, c)
            End If
        Next c
    Next j

    oEvt = Application.EnableEvents
    oScrn = Application.ScreenUpdating
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    'Clear old rows in the data range
    ws.Range(ws.Cells(dFirst, 1), ws.Cells(lastR, cDBWGrp)).ClearContents
    ws.Range(ws.Cells(dFirst, cAcosta), ws.Cells(lastR, cClientEvt)).Interior.Pattern = xlNone

    'Write sorted values
    For j = 1 To n
        r = dFirst + j - 1
        For c = 1 To cDBWGrp
            Select Case c
                Case cPromo
                    ws.Cells(r, cPromo).Formula = "=IF(R" & r & "="""","""",R" & r & "-IF(N" & r & "="""",0,N" & r & "))"
                Case cTotal
                    ws.Cells(r, cTotal).Formula = "=IF(AND(J" & r & "="""",N" & r & "=""""),"""",(IF(J" & r & "="""","""",J" & r & ")*(SUM(K" & r & ":M" & r & ")))+IF(N" & r & "="""",0,N" & r & "))"
                Case cStart, cEnd
                    d = ToSerial(sortedV(j, c))
                    If d > 0 Then
                        ws.Cells(r, c).NumberFormat = "m/d/yyyy"
                        ws.Cells(r, c).Value2 = d
                    Else
                        ws.Cells(r, c).ClearContents
                    End If
                Case cRate1, cRate2, cRate3, cUnits, cAdmin
                    If Not IsEmpty(sortedV(j, c)) And IsNumeric(sortedV(j, c)) Then
                        ws.Cells(r, c).Value2 = CDbl(sortedV(j, c))
                    ElseIf Len(Txt(sortedV(j, c))) > 0 Then
                        ws.Cells(r, c).Value2 = sortedV(j, c)
                    End If
                Case cClaimLine
                    ws.Cells(r, cClaimLine).NumberFormat = "@"
                    ws.Cells(r, cClaimLine).Value2 = CStr(sortedV(j, c))
                Case Else
                    If Len(Txt(sortedV(j, c))) > 0 Then
                        PutText ws, r, c, CStr(sortedV(j, c))
                    End If
            End Select
        Next c

        origIdx = ord(j)
        If orangeRows(origIdx) Then
            With ws.Cells(r, cAcosta)
                .NumberFormat = "@"
                .WrapText = False
                .HorizontalAlignment = xlLeft
                .Value2 = MULTI_MATCH_TXT
            End With
            ws.Range(ws.Cells(r, cAcosta), ws.Cells(r, cClientEvt)).Interior.Color = RGB(248, 203, 173)
        Else
            ResetEventFmt ws, r
        End If
    Next j

    SetupDashboard

    Application.EnableEvents = oEvt
    Application.ScreenUpdating = oScrn
    Exit Sub
EH:
    Application.EnableEvents = oEvt
    Application.ScreenUpdating = oScrn
End Sub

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
    Dim res() As String, cfNote As String, subCol As Long, grpDBW As Boolean, useRate As Boolean, sortOpt As String, subName As String
    Dim gName() As String, keys() As String, ord() As Long, pg As String
    Dim outV() As Variant, kind() As Long, bad() As Boolean, maxRows As Long, m As Long
    Dim g As Long, curGK As String, curSK As String, subOpen As Boolean, grpFirst As Long, subFirst As Long
    Dim gk As String, sk As String, subLbl As String, curSubLbl As String, curGName As String
    Dim tplPath As String, shName As String, lastOut As Long, lastTpl As Long, d As Double
    Dim outPath As String, dlDir As String, matched As Long, unmatched As String, nUnm As Long, multiNote As String
    Dim oAlerts As Boolean, tmp As Variant, lbl As Variant, nm As String, clmNo As String
    Dim rowRng As Range, sortTxt As String, fl() As Boolean

    Set wsD = SheetByName(DASH_SHEET)
    If Not LoadLayout(wsD) Then Exit Sub
    lastR = LastDataRow(wsD)
    If lastR < dFirst Then
        Ask "There are no DBW lines. Enter a Case or an Item in row " & dFirst & " and below first.", vbInformation, "GENERATE DBW"
        Exit Sub
    End If

    oAlerts = Application.DisplayAlerts
    On Error GoTo EH
    SetBusy True
    If Not LookupRows(wsD, dFirst, lastR, 0) Then GoTo Done
    SetBusy True

    '--- collect lines ---
    ReDim rowIdx(1 To lastR - dFirst + 1)
    For r = dFirst To lastR
        If Len(Txt(wsD.Cells(r, cCase).Value2)) > 0 Or Len(Txt(wsD.Cells(r, cItem).Value2)) > 0 Then
            n = n + 1
            rowIdx(n) = r
        End If
    Next r
    If n = 0 Then
        Ask "There are no DBW lines to generate.", vbInformation, "GENERATE DBW"
        GoTo Done
    End If
    v = wsD.Range(wsD.Cells(dFirst, 1), wsD.Cells(lastR, cDBWGrp)).Value2

    ReDim caseV(1 To n): ReDim rateV(1 To n): ReDim hasRate(1 To n)
    ReDim sDate(1 To n): ReDim eDate(1 To n): ReDim res(1 To n, 1 To 5)
    ReDim gName(1 To n): ReDim keys(1 To n): ReDim ord(1 To n): ReDim bad(1 To n)

    '--- pre-checks ---
    For i = 1 To n
        rr = rowIdx(i) - dFirst + 1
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
    sortOpt = ParseSortBy(wsD, grpDBW, subCol, subName, useRate)
    SetBusy True

    '--- contract validation ---
    If Not ValidateContracts(n, caseV, rateV, hasRate, sDate, eDate, res, cfNote) Then GoTo Done

    wsD.Range(wsD.Cells(dFirst, cAcosta), wsD.Cells(lastR, cClientEvt)).ClearContents
    wsD.Range(wsD.Cells(dFirst, cAcosta), wsD.Cells(lastR, cClientEvt)).Interior.Pattern = xlNone
    With wsD.Range(wsD.Cells(dFirst, cAcosta), wsD.Cells(lastR, cAcosta))
        .WrapText = wsD.Cells(dFirst, cCustEvt).WrapText
        .HorizontalAlignment = wsD.Cells(dFirst, cCustEvt).HorizontalAlignment
    End With

    Dim nMultiMatched As Long, unmRows As String, noteText As String
    For i = 1 To n
        r = rowIdx(i)
        If Len(res(i, 4)) = 0 Then
            matched = matched + 1
            For k = 1 To 3
                If Len(res(i, k)) > 0 Then wsD.Cells(r, cAcosta + k - 1).Value2 = res(i, k)
            Next k
            If Len(res(i, 5)) > 0 Then nMultiMatched = nMultiMatched + 1
        Else
            bad(i) = True
            wsD.Range(wsD.Cells(r, cAcosta), wsD.Cells(r, cClientEvt)).Interior.Color = RGB(255, 199, 206)
            nUnm = nUnm + 1
            If nUnm <= 3 Then unmRows = unmRows & IIf(Len(unmRows) > 0, ", ", "") & r
        End If
    Next i

    If nUnm = 0 Then
        noteText = "Contract match: All " & matched & " line(s) matched."
        If nMultiMatched > 0 Then
            noteText = noteText & " (" & nMultiMatched & " line(s) had multiple contract records; closest dates selected)."
        End If
    Else
        noteText = "Contract match: " & matched & "/" & n & " matched. " & nUnm & " line(s) unmatched (rows " & unmRows & IIf(nUnm > 3, ", ...", "") & ")."
    End If
    If Len(Trim$(mNotes)) > 0 Then noteText = noteText & " " & Trim$(mNotes)
    SetNote wsD, noteText

    '--- grouping and sorting ---
    For i = 1 To n
        rr = rowIdx(i) - dFirst + 1
        If grpDBW Then pg = Txt(v(rr, cDBWGrp)) Else pg = Txt(v(rr, cPGrp))
        If Len(pg) = 0 Then
            If grpDBW Then pg = Txt(v(rr, cPGrp)) Else pg = Txt(v(rr, cDBWGrp))
        End If
        If Len(pg) = 0 Then pg = "(No Group)"
        gName(i) = pg
        If pg = "(No Group)" Or bad(i) Then gk = Chr$(255) Else gk = UCase$(pg)
        keys(i) = gk & Chr$(1)
        If subCol > 0 Then keys(i) = keys(i) & PadKey(res(i, subCol)) & Chr$(1)
        If useRate Then keys(i) = keys(i) & RateKey(hasRate(i), rateV(i)) & Chr$(1)
        keys(i) = keys(i) & Format$(i, "000000")
        ord(i) = i
    Next i
    If n > 1 Then SortKeys keys, ord, 1, n

    '--- calculate Claim Line # for DBW output and Dashboard sync ---
    Dim claimNo() As Long, curClaimNo As Long, lastKey As String, incClaimNo As Long, gKey As String
    ReDim claimNo(1 To n)
    curClaimNo = 0
    lastKey = ""
    incClaimNo = 0

    For j = 1 To n
        i = ord(j)
        If Not bad(i) And gName(i) <> "(No Group)" Then
            gKey = UCase$(gName(i))
            If subCol > 0 Then gKey = gKey & "|" & UCase$(res(i, subCol))
            If useRate Then gKey = gKey & "|" & Format$(rateV(i), "0.000000")
            If gKey <> lastKey Then
                curClaimNo = curClaimNo + 1
                lastKey = gKey
            End If
            claimNo(i) = curClaimNo
        End If
    Next j

    For j = 1 To n
        i = ord(j)
        If bad(i) Or gName(i) = "(No Group)" Then
            If incClaimNo = 0 Then
                incClaimNo = curClaimNo + 1
            End If
            claimNo(i) = incClaimNo
        End If
    Next j

    For i = 1 To n
        r = rowIdx(i)
        wsD.Cells(r, cClaimLine).NumberFormat = "@"
        wsD.Cells(r, cClaimLine).Value2 = CStr(claimNo(i))
    Next i

    '--- build output rows in memory ---
    maxRows = n * 5 + 10
    ReDim outV(1 To maxRows, 1 To cDBWGrp)
    ReDim kind(1 To maxRows)
    ReDim fl(1 To maxRows)
    For j = 1 To n
        i = ord(j)
        If gName(i) = "(No Group)" Then gk = Chr$(255) Else gk = UCase$(gName(i))
        sk = "": subLbl = ""
        If subCol > 0 Then
            sk = PadKey(res(i, subCol))
            subLbl = subName & " # " & IIf(Len(res(i, subCol)) > 0, res(i, subCol), "(none)")
        End If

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
        If subCol > 0 Then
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
        rr = rowIdx(i) - dFirst + 1
        For c = 1 To cDBWGrp
            Select Case c
                Case cClaimLine
                    outV(m, c) = CStr(claimNo(i))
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
    clmNo = InfoText(wsD, 5)
    shName = SafeSheetName("DBW " & clmNo)
    If Len(Trim$(clmNo)) = 0 Then shName = "DBW"

    Application.DisplayAlerts = False
    Set wsO = SheetByName(shName)
    If Not wsO Is Nothing Then wsO.Delete

    '1. Try internal template sheet first (standalone support)
    Dim wsTpl As Worksheet
    Set wsTpl = SheetByName("DBW Template")
    If wsTpl Is Nothing Then Set wsTpl = SheetByName("Template")
    If wsTpl Is Nothing Then Set wsTpl = SheetByName("DBWTemplate")

    If Not wsTpl Is Nothing Then
        wsTpl.Copy After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
        Set wsO = ActiveSheet
        wsO.Visible = xlSheetVisible
    Else
        '2. Try external template file if present
        tplPath = ThisWorkbook.Path & "\RAW Files\" & TEMPLATE_FILE
        If Len(Dir(tplPath)) = 0 Then tplPath = ThisWorkbook.Path & "\" & TEMPLATE_FILE
        If Len(Dir(tplPath)) > 0 Then
            Set wbT = Workbooks.Open(tplPath, UpdateLinks:=0, ReadOnly:=True)
            wbT.Worksheets(1).Copy After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
            Set wsO = ActiveSheet
            wbT.Close SaveChanges:=False
            Set wbT = Nothing
        Else
            Err.Raise vbObjectError + 2030, "modDBW", "The DBW template sheet was not found in this workbook."
        End If
    End If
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
    If dInfoRow > 0 Then
        For r = 0 To 10
            wsO.Cells(2 + r, 2).NumberFormat = InfoCell(wsD, r).NumberFormat
            wsO.Cells(2 + r, 2).Value2 = InfoCell(wsD, r).Value2
        Next r
    End If
    If grpDBW Then
        sortTxt = "Sort by DBW-Group Description (P-Group Description if blank)"
    Else
        sortTxt = "Sort by P-Group Description (DBW-Group Description if blank)"
    End If
    If subCol > 0 Then sortTxt = sortTxt & ", " & subName & " #"
    If useRate Then sortTxt = sortTxt & ", Rate"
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
