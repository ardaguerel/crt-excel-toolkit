Attribute VB_Name = "modCRTPII"
Option Explicit

' ============================================================
'  Clinical Research Tools - personal data (PII) macros
'  Needs modCRTCore.
'
'  CRT_ScanPII             find personal data and highlight it (changes nothing else)
'                          + a "PII Report" sheet listing every finding
'  CRT_ActOnPII            clear / mask / initials / pseudonymise the rows
'                          marked "x" in the PII Report
'  CRT_ClearPIIHighlights  put the original cell colours back
'  CRT_BeforeYouSend       checklist of hidden content before a file leaves
'                          the unit (report in a new workbook, file unchanged)
'  CRT_CleanCopy           values-only copy of the visible sheets and cells
'  CRT_NamesToInitials     turn the selected names into initials (A.Y.)
'
'  What is found:
'   by content : TC kimlik no (checksum), TR phone numbers, e-mail,
'                TR IBAN (checksum)
'   by header  : patient and staff names, record/protocol numbers,
'                birth dates, addresses, ages (age is listed but not
'                marked for action by default)
'   other      : cell notes/comments, page headers/footers, file
'                properties (author, company, manager)
'
'  The report shows masked previews only, so it is safe to look at.
'  Pseudonymisation keys go to a separate unsaved workbook.
'  Pseudonymised data is still personal data while the key exists.
' ============================================================

Private Const REPORT_SHEET As String = "PII Report"
Private Const KEY_SHEET As String = "CRT PII Key"
Private Const PII_CLR As Long = 16764125          ' lilac

' report columns
Private Const RC_ACT As Long = 1
Private Const RC_SHEET As Long = 2
Private Const RC_CELL As Long = 3
Private Const RC_HEADER As Long = 4
Private Const RC_TYPE As Long = 5
Private Const RC_PREVIEW As Long = 6
Private Const RC_WHY As Long = 7
Private Const RC_NOTE As Long = 8
Private Const RC_START As Long = 9
Private Const RC_LEN As Long = 10
Private Const RC_FILL As Long = 11
Private Const RC_RESULT As Long = 12
Private Const RC_LAST As Long = 12

' finding types
Private Const T_ID As String = "ID number"
Private Const T_PHONE As String = "Phone"
Private Const T_MAIL As String = "E-mail"
Private Const T_IBAN As String = "IBAN"
Private Const T_PATIENT As String = "Patient name"
Private Const T_STAFF As String = "Staff name"
Private Const T_RECORD As String = "Record number"
Private Const T_BIRTH As String = "Birth date"
Private Const T_ADDRESS As String = "Address"
Private Const T_AGE As String = "Age"
Private Const T_NOTE As String = "Note/comment"
Private Const T_HEADER As String = "Page header/footer"
Private Const T_PROP As String = "File property"

' findings collected during a scan
Private fN As Long
Private fSheet() As String, fCell() As String, fHdr() As String, fType() As String
Private fPrev() As String, fWhy() As String, fNote() As String, fAct() As String
Private fStart() As Long, fLen() As Long, fFill() As Double
Private failMsg As String


' ============================================================
'  CRT_ScanPII
' ============================================================
Public Sub CRT_ScanPII()
    Const MACRO As String = "Scan PII"
    Dim wb As Workbook, ws As Worksheet, ans As String, allSheets As Boolean
    Dim rep As Worksheet, i As Long, msg As String, counts As String, hidden As Long

    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    ans = crtAskText("Scan for personal data in:" & vbLf & vbLf & _
                     "1 = this sheet only" & vbLf & _
                     "2 = all sheets of this workbook (hidden ones too)" & vbLf & vbLf & _
                     "Found cells are coloured lilac and listed on a ""PII Report"" sheet." & vbLf & _
                     "No values are changed by the scan.", "2")
    If ans = "1" Then
        allSheets = False
    ElseIf ans = "2" Then
        allSheets = True
    Else
        Exit Sub
    End If

    ' an older report: put its colours back first
    If crtSheetExists(wb, REPORT_SHEET) Then
        If crtMsg("There is already a ""PII Report"" sheet." & vbLf & _
                  "Restore its cell colours and replace it with a new scan?", vbQuestion + vbYesNo) <> vbYes Then Exit Sub
        RestoreFills wb
        Application.DisplayAlerts = False
        wb.Worksheets(REPORT_SHEET).Delete
        Application.DisplayAlerts = True
    End If

    crtFast True
    On Error GoTo Fail
    ResetFindings
    If allSheets Then
        For Each ws In wb.Worksheets
            If ws.Name <> REPORT_SHEET And ws.Name <> KEY_SHEET Then ScanSheet ws, True
        Next ws
    Else
        If TypeName(ActiveSheet) = "Worksheet" Then ScanSheet ActiveSheet, True
    End If
    ScanProperties wb

    crtStatus "Writing the report..."
    If fN = 0 Then
        crtFast False
        crtMsg "No personal data found by the checks." & vbLf & vbLf & _
               "The checks cannot see everything (for example names typed into a free-text column " & _
               "with an unusual header). Have a look yourself as well.", vbInformation
        Exit Sub
    End If
    Set rep = crtNewSheet(wb, REPORT_SHEET, False)
    WriteReport rep
    crtFast False
    crtLog MACRO, rep, fN & " findings"

    counts = TypeCounts()
    For i = 1 To fN
        If InStr(fNote(i), "hidden") > 0 Then hidden = hidden + 1
    Next i
    msg = fN & " finding(s):" & counts & vbLf & vbLf
    If hidden > 0 Then msg = msg & hidden & " of them are in hidden rows, columns or sheets." & vbLf & vbLf
    msg = msg & "Found cells are coloured lilac. The ""PII Report"" sheet lists each one (masked)." & vbLf & _
          "Rows marked x will be changed by CRT_ActOnPII; delete the x to keep a value." & vbLf & _
          "CRT_ClearPIIHighlights puts the original colours back."
    crtMsg msg, vbInformation
    Exit Sub
Fail:
    failMsg = Err.Description
    crtFast False
    crtMsg "Stopped: " & failMsg, vbExclamation
End Sub


' ============================================================
'  CRT_ActOnPII
' ============================================================
Public Sub CRT_ActOnPII()
    Const MACRO As String = "Act on PII"
    Dim wb As Workbook, rep As Worksheet, arr As Variant, n As Long, r As Long, nAct As Long
    Dim mode As String, modeName As String, ws As Worksheet, cel As Range, sheetsDone As String
    Dim kind As String, s As String, target As String, repl As String, newVal As Variant
    Dim done As Long, skipped As Long, formulas As Long, nSheets As Long, msg As String
    Dim keyWs As Worksheet, codes As Collection, nextNo As Collection, v As Variant
    Dim cmt As Object, propName As String

    Set wb = ActiveWorkbook
    If Not crtSheetExists(wb, REPORT_SHEET) Then
        crtMsg "No ""PII Report"" sheet in this workbook. Run CRT_ScanPII first.", vbExclamation
        Exit Sub
    End If
    Set rep = wb.Worksheets(REPORT_SHEET)
    n = crtLastRow(rep)
    If n < 2 Then crtMsg "The PII Report is empty.", vbInformation: Exit Sub
    arr = crtValues(rep.Range(rep.Cells(1, 1), rep.Cells(n, RC_LAST)))

    For r = 2 To n
        If Not IsBlankValue(arr(r, RC_ACT)) Then
            nAct = nAct + 1
            If InStr(1, vbLf & sheetsDone & vbLf, vbLf & CStr(arr(r, RC_SHEET)) & vbLf) = 0 And _
               CStr(arr(r, RC_SHEET)) <> "(workbook)" Then
                sheetsDone = crtAppendLine(sheetsDone, CStr(arr(r, RC_SHEET)))
                nSheets = nSheets + 1
            End If
            If InStr(CStr(arr(r, RC_NOTE)), "formula") > 0 Then formulas = formulas + 1
        End If
    Next r
    If nAct = 0 Then crtMsg "No rows are marked x in the PII Report.", vbInformation: Exit Sub

    mode = crtAskText(nAct & " item(s) are marked x. What should happen to them?" & vbLf & vbLf & _
                      "1 = clear them" & vbLf & _
                      "2 = mask (keep the last 2 characters, e.g. *********46; birth dates keep the year)" & vbLf & _
                      "3 = initials for names (A.Y.), mask the rest" & vbLf & _
                      "4 = pseudonymise: replace with codes (PT-0001, ...); the key goes to a separate unsaved workbook" & vbLf & vbLf & _
                      "Notes, page headers/footers and file properties are cleared in every option.", "2")
    Select Case mode
        Case "1": modeName = "cleared"
        Case "2": modeName = "masked"
        Case "3": modeName = "initials"
        Case "4": modeName = "pseudonymised"
        Case Else: Exit Sub
    End Select

    msg = nAct & " item(s) on " & nSheets & " sheet(s) will be " & modeName & "." & vbLf
    If formulas > 0 Then msg = msg & formulas & " of them are formulas; they become plain values." & vbLf
    msg = msg & vbLf & "A backup copy of each sheet is made first (separate unsaved workbook)." & vbLf & _
          "Note: that backup still holds the original data. Close it without saving when you are done." & vbLf & vbLf & "Continue?"
    If crtMsg(msg, vbQuestion + vbYesNo) <> vbYes Then Exit Sub

    If Len(sheetsDone) > 0 Then
        For Each v In Split(sheetsDone, vbLf)
            If crtSheetExists(wb, CStr(v)) Then crtBackupSheet wb.Worksheets(CStr(v)), MACRO
        Next v
    End If

    If mode = "4" Then
        Set keyWs = KeyBook()
        Set codes = New Collection: Set nextNo = New Collection
        LoadKey keyWs, codes, nextNo
    End If

    crtFast True
    On Error GoTo Fail
    If mode = "4" Then
        ' hand out codes top-down so PT-0001 is the first patient in the sheet
        For r = 2 To n
            If Not IsBlankValue(arr(r, RC_ACT)) Then
                kind = CStr(arr(r, RC_TYPE))
                If kind <> T_PROP And kind <> T_NOTE And kind <> T_HEADER And kind <> T_BIRTH And kind <> T_AGE Then
                    If crtSheetExists(wb, CStr(arr(r, RC_SHEET))) Then
                        Set cel = wb.Worksheets(CStr(arr(r, RC_SHEET))).Range(CStr(arr(r, RC_CELL)))
                        s = CellText(cel.Value)
                        If arr(r, RC_START) = 0 Then target = s Else target = Mid$(s, CLng(arr(r, RC_START)), CLng(arr(r, RC_LEN)))
                        If Len(target) > 0 Then
                            If MaskFor(target, kind) = CStr(arr(r, RC_PREVIEW)) Then
                                repl = PseudoCode(target, kind, codes, nextNo, keyWs, CStr(arr(r, RC_SHEET)) & "!" & CStr(arr(r, RC_CELL)))
                            End If
                        End If
                    End If
                End If
            End If
        Next r
    End If
    ' bottom-up, so several findings in one cell are replaced from the right
    For r = n To 2 Step -1
        If Not IsBlankValue(arr(r, RC_ACT)) Then
            kind = CStr(arr(r, RC_TYPE))
            If kind = T_PROP Then
                propName = Mid$(CStr(arr(r, RC_CELL)), Len("(file property: ") + 1)
                propName = Left$(propName, Len(propName) - 1)
                On Error Resume Next
                wb.BuiltinDocumentProperties(propName).Value = ""
                If Err.Number = 0 Then rep.Cells(r, RC_RESULT).Value = "cleared": done = done + 1 _
                                  Else rep.Cells(r, RC_RESULT).Value = "could not clear": skipped = skipped + 1
                Err.Clear
                On Error GoTo Fail
            ElseIf Not crtSheetExists(wb, CStr(arr(r, RC_SHEET))) Then
                rep.Cells(r, RC_RESULT).Value = "sheet not found - skipped": skipped = skipped + 1
            Else
                Set ws = wb.Worksheets(CStr(arr(r, RC_SHEET)))
                If kind = T_HEADER Then
                    ClearHeaderPart ws, CStr(arr(r, RC_CELL))
                    rep.Cells(r, RC_RESULT).Value = "cleared": done = done + 1
                ElseIf kind = T_NOTE Then
                    Set cel = ws.Range(Mid$(CStr(arr(r, RC_CELL)), Len("(note ") + 1, _
                                           Len(CStr(arr(r, RC_CELL))) - Len("(note ") - 1))
                    Set cmt = Nothing
                    On Error Resume Next
                    Set cmt = cel.Comment
                    If Not cmt Is Nothing Then cmt.Delete
                    On Error GoTo Fail
                    rep.Cells(r, RC_RESULT).Value = "deleted": done = done + 1
                Else
                    Set cel = ws.Range(CStr(arr(r, RC_CELL)))
                    s = CellText(cel.Value)
                    If arr(r, RC_START) = 0 Then
                        target = s
                    Else
                        target = Mid$(s, CLng(arr(r, RC_START)), CLng(arr(r, RC_LEN)))
                    End If
                    ' the cell must still hold what was scanned
                    If Len(target) = 0 Or MaskFor(target, kind) <> CStr(arr(r, RC_PREVIEW)) Then
                        rep.Cells(r, RC_RESULT).Value = "changed since the scan - skipped"
                        skipped = skipped + 1
                    Else
                        Select Case mode
                            Case "1": repl = ""
                            Case "2": repl = MaskFor(target, kind)
                            Case "3"
                                If kind = T_PATIENT Or kind = T_STAFF Then repl = crtInitials(target) Else repl = MaskFor(target, kind)
                            Case "4"
                                If kind = T_BIRTH Or kind = T_AGE Then
                                    repl = MaskFor(target, kind)
                                Else
                                    repl = PseudoCode(target, kind, codes, nextNo, keyWs, ws.Name & "!" & cel.Address(False, False))
                                End If
                        End Select
                        If arr(r, RC_START) = 0 Then
                            If Len(repl) = 0 Then
                                cel.ClearContents
                            Else
                                cel.Value = crtAsText(repl)
                            End If
                        Else
                            newVal = Left$(s, CLng(arr(r, RC_START)) - 1) & repl & _
                                     Mid$(s, CLng(arr(r, RC_START)) + CLng(arr(r, RC_LEN)))
                            newVal = crtCleanText(CStr(newVal))
                            If Len(newVal) = 0 Then cel.ClearContents Else cel.Value = crtAsText(CStr(newVal))
                        End If
                        SetFill cel, CDbl(arr(r, RC_FILL))
                        rep.Cells(r, RC_RESULT).Value = modeName
                        done = done + 1
                    End If
                End If
            End If
        End If
    Next r
    RestoreFills wb
    rep.Cells(1, RC_RESULT).Value = "Result"
    rep.Columns(RC_RESULT).Hidden = False
    crtFast False
    crtLog MACRO, rep, done & " " & modeName & ", " & skipped & " skipped"

    msg = done & " item(s) " & modeName & "."
    If skipped > 0 Then msg = msg & vbLf & skipped & " skipped (see the Result column of the PII Report)."
    If mode = "4" Then msg = msg & vbLf & vbLf & "The key is in the unsaved workbook with the """ & KEY_SHEET & """ sheet." & vbLf & _
                       "Save it only in an access-controlled place, never together with the shared file."
    msg = msg & vbLf & vbLf & "Delete the PII Report sheet now? (Recommended before the file is shared.)"
    If crtMsg(msg, vbQuestion + vbYesNo) = vbYes Then
        Application.DisplayAlerts = False
        rep.Delete
        Application.DisplayAlerts = True
    End If
    Exit Sub
Fail:
    failMsg = Err.Description
    crtFast False
    crtMsg "Stopped: " & failMsg & vbLf & "Backup copies of the sheets are in the separate backup workbook.", vbExclamation
End Sub


' ============================================================
'  CRT_ClearPIIHighlights
' ============================================================
Public Sub CRT_ClearPIIHighlights()
    Dim wb As Workbook, n As Long
    Set wb = ActiveWorkbook
    If Not crtSheetExists(wb, REPORT_SHEET) Then
        crtMsg "No ""PII Report"" sheet in this workbook, so the original colours are not known.", vbExclamation
        Exit Sub
    End If
    crtFast True
    n = RestoreFills(wb)
    crtFast False
    crtMsg "Original colours restored on " & n & " cell(s). The PII Report sheet was kept.", vbInformation
End Sub


' ============================================================
'  CRT_BeforeYouSend
' ============================================================
Public Sub CRT_BeforeYouSend()
    Dim wb As Workbook, ws As Worksheet, out As Workbook, os As Worksheet
    Dim res() As Variant, n As Long, i As Long, r As Long, c As Long, k As Long, s As String
    Dim ur As Range, hr As Long, hc As Long, nm As Object, links As Variant, v As Variant
    Dim warnN As Long, checkN As Long, outArr() As Variant, flag As Boolean

    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    ReDim res(1 To 500, 1 To 5)
    crtFast True
    crtStatus "Checking " & wb.Name & "..."

    ' sheets
    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVeryHidden Then
            AddCheck res, n, "Warning", "Very hidden sheet", ws.Name, "Only visible through the VBA editor.", "Delete it or make it visible and review it."
        ElseIf ws.Visible <> xlSheetVisible Then
            AddCheck res, n, "Warning", "Hidden sheet", ws.Name, "The receiver can unhide it.", "Delete it if it is not meant for the receiver."
        End If
    Next ws

    For Each ws In wb.Worksheets
        Set ur = ws.UsedRange
        ' hidden rows and columns
        hr = 0: hc = 0
        If ur.Rows.Count < 200000 Then
            For r = ur.Row To ur.Row + ur.Rows.Count - 1
                If ws.Rows(r).Hidden Then hr = hr + 1
            Next r
        End If
        For c = ur.Column To ur.Column + ur.Columns.Count - 1
            If ws.Columns(c).Hidden Then hc = hc + 1
        Next c
        If hr > 0 Or hc > 0 Then
            s = ""
            If hr > 0 Then s = hr & " hidden row(s)"
            If hc > 0 Then s = s & IIf(Len(s) > 0, ", ", "") & hc & " hidden column(s)"
            flag = False
            On Error Resume Next
            flag = ws.FilterMode
            On Error GoTo 0
            If flag Then s = s & " (a filter is on)"
            AddCheck res, n, "Warning", "Hidden rows/columns", ws.Name, s, "Delete what the receiver should not get, or use CRT_CleanCopy."
        End If
        ' notes
        k = 0
        On Error Resume Next
        k = ws.Comments.Count
        On Error GoTo 0
        If k > 0 Then AddCheck res, n, "Check", "Notes/comments", ws.Name, k & " note(s)", "Notes often hold names or remarks. Review or delete them."
        ' headers and footers
        s = HeaderFooterText(ws)
        If Len(s) > 0 Then AddCheck res, n, "Check", "Page header/footer", ws.Name, "Has text in: " & s, "Check that it does not name a patient or person."
        ' pivot tables keep a copy of their source data
        k = 0
        On Error Resume Next
        k = ws.PivotTables.Count
        On Error GoTo 0
        If k > 0 Then AddCheck res, n, "Warning", "Pivot table", ws.Name, k & " pivot table(s)", "A pivot keeps a hidden copy of all its source rows. Paste it as values before sending."
        ' pictures and shapes
        k = 0
        On Error Resume Next
        k = ws.Shapes.Count
        On Error GoTo 0
        If k > 0 Then AddCheck res, n, "Check", "Pictures/shapes", ws.Name, k & " object(s)", "Screenshots or text boxes can hold personal data."
    Next ws

    ' names
    k = 0: i = 0
    On Error Resume Next
    For Each nm In wb.Names
        k = k + 1
        flag = True
        flag = nm.Visible
        If Not flag Then i = i + 1
    Next nm
    On Error GoTo 0
    If k > 0 Then AddCheck res, n, "Check", "Named ranges", "workbook", k & " name(s)" & IIf(i > 0, ", " & i & " hidden", ""), _
                           "Names can point to hidden data or other files (Formulas > Name Manager)."
    ' links to other files
    links = Empty
    On Error Resume Next
    links = wb.LinkSources(xlExcelLinks)
    On Error GoTo 0
    If IsArray(links) Then
        s = ""
        For Each v In links
            s = crtAppendLine(s, CStr(v))
        Next v
        AddCheck res, n, "Warning", "Links to other files", "workbook", Replace(s, vbLf, "; "), "The paths show your folder names. Data > Edit Links > Break Link."
    End If
    ' file properties
    s = ""
    For Each v In Array("Author", "Last Author", "Manager", "Company")
        If Len(PropText(wb, CStr(v))) > 0 Then s = s & IIf(Len(s) > 0, ", ", "") & CStr(v) & " = " & crtInitials(PropText(wb, CStr(v)))
    Next v
    If Len(s) > 0 Then AddCheck res, n, "Check", "File properties", "workbook", s, "File > Info > Check for Issues > Inspect Document removes them."
    ' macros
    flag = False
    On Error Resume Next
    flag = wb.HasVBProject
    On Error GoTo 0
    If flag Then AddCheck res, n, "Check", "Macros", "workbook", "This file contains VBA code.", "Send an .xlsx copy unless the macros are needed."

    ' personal data in cells
    ResetFindings
    For Each ws In wb.Worksheets
        If ws.Name <> REPORT_SHEET And ws.Name <> KEY_SHEET Then ScanSheet ws, False
    Next ws
    If fN > 0 Then
        AddCheck res, n, "Warning", "Personal data in cells", "workbook", fN & " finding(s): " & Replace(Mid$(TypeCounts(), 4), vbLf & "  ", "; "), _
                 "Run CRT_ScanPII to see and handle them."
    Else
        AddCheck res, n, "OK", "Personal data in cells", "workbook", "Nothing found by the checks.", "The checks cannot see everything; look over the data yourself."
    End If
    ResetFindings

    ' output
    Set out = Workbooks.Add
    Set os = out.Worksheets(1)
    Application.DisplayAlerts = False
    Do While out.Worksheets.Count > 1
        out.Worksheets(out.Worksheets.Count).Delete
    Loop
    Application.DisplayAlerts = True
    os.Name = "Before you send"
    os.Range("A1:E1").Value = Array("Status", "Item", "Where", "Detail", "What to do")
    If n > 0 Then
        ReDim outArr(1 To n, 1 To 5)
        For i = 1 To n
            For c = 1 To 5: outArr(i, c) = res(i, c): Next c
        Next i
        os.Range("A2").Resize(n, 5).Value = outArr
        For i = 1 To n
            Select Case res(i, 1)
                Case "Warning": os.Cells(i + 1, 1).Interior.Color = CRT_CLR_BAD: warnN = warnN + 1
                Case "Check": os.Cells(i + 1, 1).Interior.Color = CRT_CLR_CHECK: checkN = checkN + 1
                Case Else: os.Cells(i + 1, 1).Interior.Color = CRT_CLR_OK
            End Select
        Next i
    End If
    crtFormatOutput os, n + 1, 5
    os.Columns(4).ColumnWidth = 60: os.Columns(5).ColumnWidth = 60
    os.Range(os.Cells(2, 4), os.Cells(n + 1, 5)).WrapText = True
    crtFast False
    crtMsg "Checked """ & wb.Name & """: " & warnN & " warning(s), " & checkN & " item(s) to check." & vbLf & _
           "The list is in a new unsaved workbook. Your file was not changed.", vbInformation
End Sub


' ============================================================
'  CRT_CleanCopy
' ============================================================
Public Sub CRT_CleanCopy()
    Dim wb As Workbook, out As Workbook, ws As Worksheet, os As Worksheet, firstNew As Boolean
    Dim ur As Range, vals As Variant, rows() As Long, cols() As Long, nr As Long, nc As Long
    Dim r As Long, c As Long, o() As Variant, sheetsN As Long, dropped As Long, v As Variant

    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    If crtMsg("Make a clean copy of """ & wb.Name & """?" & vbLf & vbLf & _
              "- only visible sheets, rows and columns" & vbLf & _
              "- formulas become values" & vbLf & _
              "- notes, names, links, pivots, pictures and macros are left out" & vbLf & vbLf & _
              "The copy opens as a new unsaved workbook; your file is not changed.", vbQuestion + vbYesNo) <> vbYes Then Exit Sub

    crtFast True
    On Error GoTo Fail
    Set out = Workbooks.Add
    Application.DisplayAlerts = False
    Do While out.Worksheets.Count > 1
        out.Worksheets(out.Worksheets.Count).Delete
    Loop
    Application.DisplayAlerts = True
    firstNew = True
    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible And ws.Name <> REPORT_SHEET Then
            crtStatus "Copying " & ws.Name & "..."
            If firstNew Then
                Set os = out.Worksheets(1)
                firstNew = False
            Else
                Set os = out.Worksheets.Add(After:=out.Sheets(out.Sheets.Count))
            End If
            On Error Resume Next
            os.Name = ws.Name
            On Error GoTo Fail
            sheetsN = sheetsN + 1
            Set ur = ws.UsedRange
            If crtLastRow(ws) > 0 Then
                vals = crtValues(ws.Range(ws.Cells(1, 1), ws.Cells(ur.Row + ur.Rows.Count - 1, ur.Column + ur.Columns.Count - 1)))
                ReDim rows(1 To UBound(vals, 1)): ReDim cols(1 To UBound(vals, 2))
                nr = 0: nc = 0
                For r = 1 To UBound(vals, 1)
                    If Not ws.Rows(r).Hidden Then nr = nr + 1: rows(nr) = r Else dropped = dropped + 1
                Next r
                For c = 1 To UBound(vals, 2)
                    If Not ws.Columns(c).Hidden Then nc = nc + 1: cols(nc) = c Else dropped = dropped + 1
                Next c
                If nr > 0 And nc > 0 Then
                    ReDim o(1 To nr, 1 To nc)
                    For r = 1 To nr
                        For c = 1 To nc
                            v = vals(rows(r), cols(c))
                            If IsError(v) Then
                                o(r, c) = Empty
                            ElseIf VarType(v) = vbString Then
                                o(r, c) = crtAsText(CStr(v))
                            Else
                                o(r, c) = v
                            End If
                        Next c
                    Next r
                    os.Range("A1").Resize(nr, nc).Value = o
                    For c = 1 To nc
                        os.Columns(c).ColumnWidth = ws.Columns(cols(c)).ColumnWidth
                        CopyColumnFormat ws, os, vals, rows, nr, cols(c), c
                    Next c
                    If ws.Cells(rows(1), cols(1)).Font.Bold Then os.Rows(1).Font.Bold = True
                End If
            End If
        End If
    Next ws
    If sheetsN = 0 Then
        Application.DisplayAlerts = False
        out.Close False
        Application.DisplayAlerts = True
        crtFast False
        crtMsg "No visible sheets to copy.", vbExclamation
        Exit Sub
    End If
    out.Activate
    out.Worksheets(1).Activate
    crtFast False
    If crtMsg("Clean copy made: " & sheetsN & " sheet(s)" & IIf(dropped > 0, ", " & dropped & " hidden row(s)/column(s) left out", "") & "." & vbLf & _
              "It is unsaved. New files carry your name as author; check File > Info before sending." & vbLf & vbLf & _
              "Scan the copy for personal data now?", vbQuestion + vbYesNo) = vbYes Then CRT_ScanPII
    Exit Sub
Fail:
    failMsg = Err.Description
    crtFast False
    crtMsg "Stopped: " & failMsg, vbExclamation
End Sub


' ============================================================
'  CRT_NamesToInitials
' ============================================================
Public Sub CRT_NamesToInitials()
    Const MACRO As String = "Names to Initials"
    Dim ws As Worksheet, sel As Range, cel As Range, hdrRow As Long, n As Long, skip As Long
    Dim lastR As Long, lastC As Long, s As String

    Dim defAddr As String
    On Error Resume Next
    defAddr = Selection.Address
    On Error GoTo 0
    Set sel = crtAskRange("Select the cells or column(s) with names to turn into initials" & vbLf & _
                          "(""Ayse Yilmaz"" -> ""A.Y."", ""Dr. Can Er"" -> ""Dr. C.E."").", defAddr)
    If sel Is Nothing Then Exit Sub
    Set ws = crtSheetOf(sel)
    If Not crtTable(ws, hdrRow, lastR, lastC) Then Exit Sub
    Set sel = Application.Intersect(sel, ws.Range(ws.Cells(1, 1), ws.Cells(lastR, lastC)))
    If sel Is Nothing Then Exit Sub

    For Each cel In sel.Cells
        If cel.Row <> hdrRow Then
            If LooksLikeName(cel.Value) And Not cel.HasFormula Then
                n = n + 1
            ElseIf Not IsBlankValue(cel.Value) Then
                skip = skip + 1
            End If
        End If
    Next cel
    If n = 0 Then crtMsg "No names found in the selection (cells with digits are skipped).", vbInformation: Exit Sub
    If crtMsg(n & " name(s) will become initials." & IIf(skip > 0, vbLf & skip & " other value(s) stay as they are.", "") & vbLf & _
              "The header row is skipped. A backup copy of the sheet is made first." & vbLf & vbLf & "Continue?", _
              vbQuestion + vbYesNo) <> vbYes Then Exit Sub

    crtBackupSheet ws, MACRO
    crtFast True
    For Each cel In sel.Cells
        If cel.Row <> hdrRow Then
            If LooksLikeName(cel.Value) And Not cel.HasFormula Then
                s = crtInitials(CStr(cel.Value))
                cel.Value = s
            End If
        End If
    Next cel
    crtFast False
    crtLog MACRO, ws, n & " names"
    crtMsg n & " name(s) changed to initials.", vbInformation
End Sub


' ============================================================
'  Initials (public: also used by other modules)
' ============================================================
Public Function crtInitials(ByVal s As String) As String
    Dim w As Variant, t As String, lead As String, out As String, k As String
    s = crtCleanText(Replace(Replace(s, ",", " "), "-", " "))
    For Each w In Split(s, " ")
        t = CStr(w)
        If Len(t) > 0 Then
            k = Replace(crtKey(t), ".", "")
            Select Case k
                Case "DR", "PROF", "DOC", "UZM", "OP", "MD", "PHD", "HEM", "ECZ", "PROFDR", "DOCDR", "UZMDR", "OPDR", "MR", "MRS", "MS"
                    lead = lead & t & " "
                Case Else
                    If Len(Replace(t, ".", "")) > 0 Then out = out & UCase$(Left$(Replace(t, ".", ""), 1)) & "."
            End Select
        End If
    Next w
    crtInitials = Trim$(lead & out)
End Function


' ============================================================
'  Scanning
' ============================================================
Private Sub ResetFindings()
    fN = 0
    ReDim fSheet(1 To 100): ReDim fCell(1 To 100): ReDim fHdr(1 To 100): ReDim fType(1 To 100)
    ReDim fPrev(1 To 100): ReDim fWhy(1 To 100): ReDim fNote(1 To 100): ReDim fAct(1 To 100)
    ReDim fStart(1 To 100): ReDim fLen(1 To 100): ReDim fFill(1 To 100)
End Sub

Private Sub AddFinding(ByVal sh As String, ByVal addr As String, ByVal hdr As String, ByVal kind As String, _
                       ByVal preview As String, ByVal why As String, ByVal note As String, _
                       ByVal st As Long, ByVal ln As Long, ByVal fill As Double)
    Dim m As Long
    fN = fN + 1
    If fN > UBound(fSheet) Then
        m = UBound(fSheet) * 2
        ReDim Preserve fSheet(1 To m): ReDim Preserve fCell(1 To m): ReDim Preserve fHdr(1 To m)
        ReDim Preserve fType(1 To m): ReDim Preserve fPrev(1 To m): ReDim Preserve fWhy(1 To m)
        ReDim Preserve fNote(1 To m): ReDim Preserve fAct(1 To m): ReDim Preserve fStart(1 To m)
        ReDim Preserve fLen(1 To m): ReDim Preserve fFill(1 To m)
    End If
    fSheet(fN) = sh: fCell(fN) = addr: fHdr(fN) = hdr: fType(fN) = kind
    fPrev(fN) = preview: fWhy(fN) = why: fNote(fN) = note
    fStart(fN) = st: fLen(fN) = ln: fFill(fN) = fill
    If kind = T_AGE Then fAct(fN) = "" Else fAct(fN) = "x"
End Sub

' Scans one sheet. mark = True colours the cells and records their fill.
Private Sub ScanSheet(ByVal ws As Worksheet, ByVal mark As Boolean)
    Dim lastR As Long, lastC As Long, hdrRow As Long, vals As Variant, hTypes() As String, hText() As String
    Dim r As Long, c As Long, v As Variant, s As String, kind As String, note As String, sheetNote As String
    Dim kinds() As String, starts() As Long, lens() As Long, k As Long, i As Long
    Dim cel As Range, fill As Double, cmt As Object, hf As String, part As Variant
    Dim lk() As String, lkLabel() As String, c2 As Long, t As String, lab As String

    lastR = crtLastRow(ws): lastC = crtLastCol(ws)
    If ws.Visible = xlSheetVeryHidden Then
        sheetNote = "very hidden sheet"
    ElseIf ws.Visible <> xlSheetVisible Then
        sheetNote = "hidden sheet"
    End If

    If lastR > 0 And lastC > 0 Then
        crtStatus "Scanning " & ws.Name & "..."
        vals = crtValues(ws.Range(ws.Cells(1, 1), ws.Cells(lastR, lastC)))
        hdrRow = TableHeaderRow(vals, crtHeaderRow(ws), lastR, lastC)
        ReDim hTypes(1 To lastC): ReDim hText(1 To lastC)
        If hdrRow > 0 Then
            For c = 1 To lastC
                hText(c) = crtCleanText(CStr(crtSafe(vals(hdrRow, c))))
                hTypes(c) = HeaderType(vals(hdrRow, c))
            Next c
        End If
        ' label : value pairs above the table (report layouts: "Hasta Adi : ...")
        ReDim lk(1 To lastR, 1 To lastC): ReDim lkLabel(1 To lastR, 1 To lastC)
        For r = 1 To lastR
            If r < hdrRow Or hdrRow = 0 Then
                For c = 1 To lastC - 1
                    v = vals(r, c)
                    If VarType(v) = vbString Then
                        t = HeaderType(v)
                        If Len(t) > 0 Then
                            For c2 = c + 1 To IIf(c + 10 < lastC, c + 10, lastC)
                                If Not IsBlankValue(vals(r, c2)) Then
                                    If crtCleanText(CStr(crtSafe(vals(r, c2)))) <> ":" Then
                                        If ValueFits(vals(r, c2), t) Then
                                            lk(r, c2) = t: lkLabel(r, c2) = crtCleanText(Replace(CStr(v), ":", ""))
                                        End If
                                        Exit For
                                    End If
                                End If
                            Next c2
                        End If
                    End If
                Next c
            End If
        Next r

        For r = 1 To lastR
            If r <> hdrRow Then
                For c = 1 To lastC
                    v = vals(r, c)
                    If Not IsBlankValue(v) And Not IsError(v) Then
                        k = 0
                        kind = ""
                        lab = HdrFor(hText, c, hdrRow, r)
                        If Len(lk(r, c)) > 0 Then kind = lk(r, c): lab = lkLabel(r, c)
                        If r > hdrRow And hdrRow > 0 And Len(kind) = 0 Then
                            If Len(hTypes(c)) > 0 Then
                                If ValueFits(v, hTypes(c)) Then kind = hTypes(c)
                            End If
                        End If
                        If Len(kind) > 0 Then
                            k = 1
                            ReDim kinds(1 To 1): ReDim starts(1 To 1): ReDim lens(1 To 1)
                            kinds(1) = kind: starts(1) = 0: lens(1) = 0
                        Else
                            s = CellText(v)
                            If Len(s) >= 6 Then k = ScanText(s, kinds, starts, lens)
                        End If
                        If k > 0 Then
                            Set cel = ws.Cells(r, c)
                            note = sheetNote
                            If ws.Rows(r).Hidden Then note = JoinNote(note, "hidden row")
                            If ws.Columns(c).Hidden Then note = JoinNote(note, "hidden column")
                            If cel.HasFormula Then note = JoinNote(note, "formula")
                            fill = -1
                            If mark Then
                                If cel.Interior.ColorIndex <> xlNone Then fill = cel.Interior.Color
                            End If
                            s = CellText(v)
                            For i = 1 To k
                                If starts(i) = 0 Then
                                    AddFinding ws.Name, cel.Address(False, False), lab, kinds(i), _
                                               MaskFor(s, kinds(i)), IIf(Len(lk(r, c)) > 0, "label next to it", "column header"), _
                                               note, 0, 0, fill
                                Else
                                    AddFinding ws.Name, cel.Address(False, False), lab, kinds(i), _
                                               MaskFor(Mid$(s, starts(i), lens(i)), kinds(i)), "content", note, starts(i), lens(i), fill
                                End If
                            Next i
                            If mark Then cel.Interior.Color = PII_CLR
                        End If
                    End If
                Next c
            End If
        Next r
    End If

    ' notes / comments
    On Error Resume Next
    For Each cmt In ws.Comments
        s = ""
        s = cmt.Text
        If Len(crtCleanText(s)) > 0 Then
            AddFinding ws.Name, "(note " & cmt.Parent.Address(False, False) & ")", "", T_NOTE, _
                       "(" & Len(s) & " characters)", "note", sheetNote, 0, 0, -1
        End If
    Next cmt
    ' page header / footer
    For Each part In Array("LeftHeader", "CenterHeader", "RightHeader", "LeftFooter", "CenterFooter", "RightFooter")
        hf = ""
        hf = CallByName(ws.PageSetup, CStr(part), VbGet)
        If HasRealText(hf) Then
            AddFinding ws.Name, "(page " & LCase$(CStr(part)) & ")", "", T_HEADER, "(" & Len(hf) & " characters)", _
                       "page setup", sheetNote, 0, 0, -1
        End If
    Next part
    On Error GoTo 0
End Sub

' The table's header row. A row of "label : value" pairs (a report's patient
' block) is not a header; then the next row with several labels is used.
Private Function TableHeaderRow(vals As Variant, ByVal h As Long, ByVal lastR As Long, ByVal lastC As Long) As Long
    Dim r As Long, c As Long, txt As Long, pairs As Boolean, s As String
    If h = 0 Then Exit Function
    For r = h To lastR
        If r > h + 60 Then Exit For
        txt = 0: pairs = False
        For c = 1 To lastC
            If VarType(vals(r, c)) = vbString Then
                s = crtCleanText(vals(r, c))
                If Len(s) > 0 Then
                    txt = txt + 1
                    If s = ":" Or Right$(s, 1) = ":" Then pairs = True
                End If
            End If
        Next c
        If r = h And Not pairs Then TableHeaderRow = h: Exit Function
        If r > h And Not pairs And txt >= 2 Then TableHeaderRow = r: Exit Function
    Next r
End Function

Private Sub ScanProperties(ByVal wb As Workbook)
    Dim p As Variant, s As String
    For Each p In Array("Author", "Last Author", "Manager", "Company")
        s = PropText(wb, CStr(p))
        If Len(s) > 0 Then AddFinding "(workbook)", "(file property: " & CStr(p) & ")", "", T_PROP, _
                                      crtInitials(s), "file property", "", 0, 0, -1
    Next p
End Sub

Private Function PropText(ByVal wb As Workbook, ByVal nm As String) As String
    On Error Resume Next
    PropText = crtCleanText(CStr(wb.BuiltinDocumentProperties(nm).Value))
End Function

Private Function HdrFor(hText() As String, ByVal c As Long, ByVal hdrRow As Long, ByVal r As Long) As String
    If hdrRow > 0 And r > hdrRow Then HdrFor = hText(c)
End Function

Private Function JoinNote(ByVal a As String, ByVal b As String) As String
    If Len(a) = 0 Then JoinNote = b Else JoinNote = a & ", " & b
End Function

' Value as text for scanning: whole numbers without decimals, dates as dd.mm.yyyy
Private Function CellText(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    Select Case VarType(v)
        Case vbDate
            CellText = Format$(v, "dd.mm.yyyy")
        Case vbDouble, vbSingle, vbCurrency, vbLong, vbInteger, vbDecimal
            If v = Int(v) And Abs(v) < 1E+15 Then CellText = Format$(v, "0") Else CellText = CStr(v)
        Case vbBoolean
            CellText = ""
        Case Else
            CellText = crtCleanText(CStr(v))
    End Select
End Function

' ---- header types --------------------------------------------
Private Function HeaderType(ByVal h As Variant) As String
    Dim k As String, sk As String
    k = crtKey(h)
    If Len(k) = 0 Or Len(k) > 40 Then Exit Function
    k = Replace(Replace(Replace(Replace(Replace(k, ".", " "), "_", " "), "-", " "), "/", " "), ":", " ")
    k = crtCleanText(k)
    sk = " " & k & " "
    ' money, counts and descriptions are never personal data
    If HasAny(sk, "TUTAR|FIYAT|UCRET|PRIM|ORAN|ADET|MIKTAR|PRICE|AMOUNT|FEE|TOTAL|TOPLAM|KDV|INDIRIM|SAYI|COUNT|BEDEL|MALIYET|COST") Then Exit Function
    If HasWord(sk, "PAY|PAYI|TIPI|TURU|TYPE|GRUBU|GROUP|DURUM|DURUMU|STATUS|BRANS|BRANSI|BOLUM|BOLUMU|BIRIM|BIRIMI|UNVAN|UNVANI|SERVIS|SERVISI|KURUM|KURUMU") Then Exit Function

    If HasAny(sk, "TCKN|KIMLIK|PASAPORT|PASSPORT|NATIONAL ID|SSN") Or HasWord(sk, "TC|YKN|SICIL") Then HeaderType = T_ID: Exit Function
    If HasAny(sk, "E POSTA|EPOSTA|EMAIL|E MAIL") Or HasWord(sk, "MAIL") Then HeaderType = T_MAIL: Exit Function
    If HasAny(sk, "IBAN") Then HeaderType = T_IBAN: Exit Function
    If HasAny(sk, "TELEFON|PHONE|MOBILE|GSM") Or HasWord(sk, "TEL|CEP|FAX|FAKS") Then HeaderType = T_PHONE: Exit Function
    If HasAny(sk, "ADRES|ADDRESS|MAHALLE|SOKAK|POSTA KODU|POSTAL|ZIP") Or HasWord(sk, "ILCE|SEHIR|CITY") Then HeaderType = T_ADDRESS: Exit Function
    If HasAny(sk, "DOGUM|BIRTH") Or HasWord(sk, "DOB") Then HeaderType = T_BIRTH: Exit Function
    ' other dates and times (protocol opening date, admission time ...) are not identifiers
    If HasAny(sk, "TARIH|DATE|SAAT|TIME|ZAMAN") Then Exit Function
    If HasAny(sk, "HASTA NO|HASTA ID|HASTA KOD|PROTOKOL|PROTOCOL NO|DOSYA NO|KAYIT NO|MRN|PATIENT NO|PATIENT ID|BASVURU NO|KABUL NO|BARKOD|BARCODE|SGK NO") Then HeaderType = T_RECORD: Exit Function
    If k = "YAS" Or k = "YASI" Or k = "AGE" Or k = "HASTA YASI" Then HeaderType = T_AGE: Exit Function

    Select Case k
        Case "HASTA", "HASTA ADI", "HASTA ADI SOYADI", "HASTA AD SOYAD", "HASTA ADSOYAD", "HASTA ISMI", "HASTA SOYADI", _
             "AD SOYAD", "ADI SOYADI", "AD SOYADI", "ADSOYAD", "ADI", "SOYADI", "AD", "SOYAD", "ISIM", "ISIM SOYISIM", _
             "PATIENT", "PATIENT NAME", "NAME", "FULL NAME", "FIRST NAME", "LAST NAME", "SURNAME", "GIVEN NAME"
            HeaderType = T_PATIENT: Exit Function
    End Select
    If HasAny(sk, "DOKTOR|DOCTOR|HEKIM|HEMSIRE|NURSE|PERSONEL|PHYSICIAN|YONLENDIREN|ISTEYEN|ONAYLAYAN|KAYDEDEN|KULLANICI|OPERATOR|TEKNISYEN|SORUMLU ARASTIRMACI|INVESTIGATOR") _
       Or HasWord(sk, "DR|USER") Then
        If Not HasWord(sk, "NO|ID|KOD|KODU|CODE") Then HeaderType = T_STAFF
    End If
End Function

Private Function HasAny(ByVal sk As String, ByVal parts As String) As Boolean
    Dim p As Variant
    For Each p In Split(parts, "|")
        If InStr(1, sk, CStr(p), vbBinaryCompare) > 0 Then HasAny = True: Exit Function
    Next p
End Function

Private Function HasWord(ByVal sk As String, ByVal words As String) As Boolean
    Dim p As Variant
    For Each p In Split(words, "|")
        If InStr(1, sk, " " & CStr(p) & " ", vbBinaryCompare) > 0 Then HasWord = True: Exit Function
    Next p
End Function

' Does the value look like what the header says?
Private Function ValueFits(ByVal v As Variant, ByVal kind As String) As Boolean
    Dim s As String, d As Date, x As Double
    s = CellText(v)
    Select Case kind
        Case T_PATIENT, T_STAFF
            ValueFits = LooksLikeName(v)
        Case T_BIRTH
            If VarType(v) = vbDate Then
                ValueFits = True
            ElseIf VarType(v) = vbString Then
                ValueFits = crtParseDate(CStr(v), d)
            ElseIf IsNumeric(v) Then
                ValueFits = (v > 3000 And v < 80000)       ' date serial
            End If
        Case T_AGE
            If IsNumeric(v) And VarType(v) <> vbBoolean Then
                x = CDbl(v): ValueFits = (x >= 0 And x <= 120)
            End If
        Case T_RECORD
            ValueFits = (Len(s) >= 3)
        Case T_ADDRESS
            ValueFits = (Len(s) >= 4 And VarType(v) = vbString)
        Case Else
            ValueFits = (Len(s) >= 5)
    End Select
End Function

Private Function LooksLikeName(ByVal v As Variant) As Boolean
    Dim s As String, i As Long, ch As String, letters As Long
    If VarType(v) <> vbString Then Exit Function
    s = crtCleanText(CStr(v))
    If Len(s) < 2 Or Len(s) > 60 Then Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then Exit Function
        If UCase$(ch) <> LCase$(ch) Then letters = letters + 1
    Next i
    If letters < 2 Then Exit Function
    Select Case crtKey(s)
        Case "YOK", "NONE", "N/A", "NA", "BILINMIYOR", "UNKNOWN", "TEST", "DIGER", "OTHER"
            Exit Function
    End Select
    LooksLikeName = True
End Function

' ---- content patterns ----------------------------------------
' Finds e-mails, IBANs, TC kimlik numbers and phone numbers in a text.
' Returns the count; kinds/starts/lens hold each match (1-based start).
Private Function ScanText(ByVal s As String, kinds() As String, starts() As Long, lens() As Long) As Long
    Dim n As Long, i As Long, j As Long, L As Long, a As Long, b As Long, ch As String
    Dim used() As Boolean, digits As String, sepCount As Long, runStart As Long, runEnd As Long
    Dim plus As Boolean, d As String, ok As Boolean, kind As String

    L = Len(s)
    ReDim used(1 To L + 1)
    ReDim kinds(1 To 10): ReDim starts(1 To 10): ReDim lens(1 To 10)

    ' e-mail
    i = InStr(1, s, "@")
    Do While i > 0
        a = i - 1
        Do While a >= 1
            If Not IsMailChar(Mid$(s, a, 1), True) Then Exit Do
            a = a - 1
        Loop
        a = a + 1
        b = i + 1
        Do While b <= L
            If Not IsMailChar(Mid$(s, b, 1), False) Then Exit Do
            b = b + 1
        Loop
        b = b - 1
        Do While b > i And Mid$(s, b, 1) = "."
            b = b - 1
        Loop
        If a < i And b > i + 2 Then
            If InStr(Mid$(s, i + 2, b - i - 1), ".") > 0 Then
                AddMatch n, kinds, starts, lens, T_MAIL, a, b - a + 1, used
            End If
        End If
        i = InStr(i + 1, s, "@")
    Loop

    ' IBAN: TR + 24 digits, spaces allowed
    i = InStr(1, s, "TR", vbTextCompare)
    Do While i > 0
        ok = True
        If i > 1 Then
            ch = Mid$(s, i - 1, 1)
            If UCase$(ch) <> LCase$(ch) Then ok = False
        End If
        If ok And Not used(i) Then
            digits = "": j = i + 2
            Do While j <= L And Len(digits) < 24
                ch = Mid$(s, j, 1)
                If ch >= "0" And ch <= "9" Then
                    digits = digits & ch
                ElseIf ch <> " " Then
                    Exit Do
                End If
                j = j + 1
            Loop
            If Len(digits) = 24 Then
                If IbanOk(digits) Then AddMatch n, kinds, starts, lens, T_IBAN, i, j - i, used
            End If
        End If
        i = InStr(i + 2, s, "TR", vbTextCompare)
    Loop

    ' digit runs (single separators " -()./" allowed inside, optional leading +)
    i = 1
    Do While i <= L
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" And Not used(i) Then
            runStart = i: plus = False
            If i > 1 Then
                If Mid$(s, i - 1, 1) = "+" Then plus = True: runStart = i - 1
                If Mid$(s, i - 1, 1) = "(" Then runStart = i - 1
            End If
            digits = "": sepCount = 0: j = i
            Do While j <= L
                ch = Mid$(s, j, 1)
                If ch >= "0" And ch <= "9" And Not used(j) Then
                    digits = digits & ch: runEnd = j
                ElseIf InStr(" -()./", ch) > 0 And j < L Then
                    ch = Mid$(s, j + 1, 1)
                    If Not (ch >= "0" And ch <= "9") Then
                        If Mid$(s, j, 1) = ")" Then
                            If j + 1 <= L Then
                                If Mid$(s, j + 1, 1) = " " And j + 2 <= L Then
                                    ch = Mid$(s, j + 2, 1)
                                    If ch >= "0" And ch <= "9" Then sepCount = sepCount + 1: j = j + 1: GoTo NextChar
                                End If
                            End If
                        End If
                        Exit Do
                    End If
                    sepCount = sepCount + 1
                Else
                    Exit Do
                End If
NextChar:
                j = j + 1
            Loop
            kind = ""
            If sepCount = 0 And Len(digits) = 11 And IsTckn(digits) Then
                kind = T_ID
            Else
                d = digits
                If plus Or (Left$(d, 2) = "90" And Len(d) = 12) Then
                    If Left$(d, 2) = "90" And Len(d) = 12 Then d = "0" & Mid$(d, 3)
                End If
                If Len(d) = 11 And Left$(d, 1) = "0" And InStr("2345", Mid$(d, 2, 1)) > 0 Then
                    If sepCount > 0 Or Left$(digits, 1) = "0" Or plus Then kind = T_PHONE
                ElseIf Len(d) = 10 And Left$(d, 1) = "5" And sepCount >= 2 Then
                    kind = T_PHONE
                End If
            End If
            If Len(kind) > 0 Then
                AddMatch n, kinds, starts, lens, kind, runStart, runEnd - runStart + 1, used
            End If
            i = runEnd + 1
        Else
            i = i + 1
        End If
    Loop

    ' report in left-to-right order
    SortMatches n, kinds, starts, lens
    ScanText = n
End Function

Private Sub AddMatch(n As Long, kinds() As String, starts() As Long, lens() As Long, _
                     ByVal kind As String, ByVal st As Long, ByVal ln As Long, used() As Boolean)
    Dim i As Long
    n = n + 1
    If n > UBound(kinds) Then
        ReDim Preserve kinds(1 To n * 2): ReDim Preserve starts(1 To n * 2): ReDim Preserve lens(1 To n * 2)
    End If
    kinds(n) = kind: starts(n) = st: lens(n) = ln
    For i = st To st + ln - 1
        If i <= UBound(used) Then used(i) = True
    Next i
End Sub

Private Sub SortMatches(ByVal n As Long, kinds() As String, starts() As Long, lens() As Long)
    Dim i As Long, j As Long, tk As String, ts As Long, tl As Long
    For i = 2 To n
        tk = kinds(i): ts = starts(i): tl = lens(i)
        j = i - 1
        Do While j >= 1
            If starts(j) <= ts Then Exit Do
            kinds(j + 1) = kinds(j): starts(j + 1) = starts(j): lens(j + 1) = lens(j)
            j = j - 1
        Loop
        kinds(j + 1) = tk: starts(j + 1) = ts: lens(j + 1) = tl
    Next i
End Sub

Private Function IsMailChar(ByVal ch As String, ByVal localPart As Boolean) As Boolean
    If (ch >= "a" And ch <= "z") Or (ch >= "A" And ch <= "Z") Or (ch >= "0" And ch <= "9") Then IsMailChar = True: Exit Function
    If ch = "." Or ch = "-" Then IsMailChar = True: Exit Function
    If localPart And (ch = "_" Or ch = "+" Or ch = "%") Then IsMailChar = True
End Function

Public Function crtIsTckn(ByVal d As String) As Boolean
    crtIsTckn = IsTckn(d)
End Function

Private Function IsTckn(ByVal d As String) As Boolean
    Dim i As Long, a(1 To 11) As Long, odd As Long, ev As Long
    If Len(d) <> 11 Then Exit Function
    If Not IsAllDigits(d) Then Exit Function
    If Left$(d, 1) = "0" Then Exit Function
    For i = 1 To 11
        a(i) = CLng(Mid$(d, i, 1))
    Next i
    odd = a(1) + a(3) + a(5) + a(7) + a(9)
    ev = a(2) + a(4) + a(6) + a(8)
    If (((odd * 7 - ev) Mod 10) + 10) Mod 10 <> a(10) Then Exit Function
    If (odd + ev + a(10)) Mod 10 <> a(11) Then Exit Function
    IsTckn = True
End Function

' digits = the 24 digits after "TR"
Private Function IbanOk(ByVal digits As String) As Boolean
    Dim s As String, i As Long, m As Long
    s = Mid$(digits, 3) & "2927" & Left$(digits, 2)
    For i = 1 To Len(s)
        m = (m * 10 + CLng(Mid$(s, i, 1))) Mod 97
    Next i
    IbanOk = (m = 1)
End Function

Private Function HasRealText(ByVal hf As String) As Boolean
    Dim s As String, i As Long, ch As Variant, p As Long, q As Long
    s = hf
    ' drop font codes &"Arial,Bold" and size codes &12
    Do
        p = InStr(s, "&""")
        If p = 0 Then Exit Do
        q = InStr(p + 2, s, """")
        If q = 0 Then Exit Do
        s = Left$(s, p - 1) & Mid$(s, q + 1)
    Loop
    ' drop &P &N &D &T &F &A &Z &G &B &I &U &S &E &X &Y &K
    i = 1
    Do While i <= Len(s)
        If Mid$(s, i, 1) = "&" And i < Len(s) Then
            s = Left$(s, i - 1) & Mid$(s, i + 2)
        Else
            i = i + 1
        End If
    Loop
    s = crtKey(s)
    For Each ch In Array("PAGE", "SAYFA", "OF", "/", "-", ":", ".", "(", ")")
        s = Replace(s, CStr(ch), "")
    Next ch
    For i = 0 To 9
        s = Replace(s, CStr(i), "")
    Next i
    HasRealText = (Len(Trim$(s)) > 0)
End Function

Private Function HeaderFooterText(ByVal ws As Worksheet) As String
    Dim part As Variant, hf As String, s As String
    On Error Resume Next
    For Each part In Array("LeftHeader", "CenterHeader", "RightHeader", "LeftFooter", "CenterFooter", "RightFooter")
        hf = ""
        hf = CallByName(ws.PageSetup, CStr(part), VbGet)
        If HasRealText(hf) Then s = s & IIf(Len(s) > 0, ", ", "") & LCase$(CStr(part))
    Next part
    HeaderFooterText = s
End Function

Private Sub ClearHeaderPart(ByVal ws As Worksheet, ByVal cellText As String)
    ' cellText is "(page leftheader)" etc.
    Dim part As Variant
    For Each part In Array("LeftHeader", "CenterHeader", "RightHeader", "LeftFooter", "CenterFooter", "RightFooter")
        If cellText = "(page " & LCase$(CStr(part)) & ")" Then
            On Error Resume Next
            CallByName ws.PageSetup, CStr(part), VbLet, ""
            On Error GoTo 0
            Exit Sub
        End If
    Next part
End Sub

' ---- masking --------------------------------------------------
Private Function MaskFor(ByVal s As String, ByVal kind As String) As String
    Dim p As Long, i As Long, ch As String, out As String, keep As Long, d As Date, x As Double
    s = crtCleanText(s)
    If Len(s) = 0 Then Exit Function
    Select Case kind
        Case T_PATIENT, T_STAFF
            ' first letter of each word, the rest as *
            For i = 1 To Len(s)
                ch = Mid$(s, i, 1)
                If i = 1 Then
                    out = out & ch
                ElseIf Mid$(s, i - 1, 1) = " " Or Mid$(s, i - 1, 1) = "." Or ch = " " Or ch = "." Then
                    out = out & ch
                Else
                    out = out & "*"
                End If
            Next i
            MaskFor = out
        Case T_BIRTH
            If crtParseDate(s, d) Then
                MaskFor = CStr(Year(d))
            ElseIf IsNumeric(s) Then
                x = CDbl(s)
                If x > 3000 And x < 80000 Then MaskFor = CStr(Year(CDate(x))) Else MaskFor = "****"
            Else
                MaskFor = "****"
            End If
        Case T_AGE
            If IsNumeric(s) Then
                x = Int(CDbl(s) / 10) * 10
                MaskFor = x & "-" & (x + 9)
            Else
                MaskFor = "**"
            End If
        Case T_MAIL
            p = InStr(s, "@")
            If p > 1 Then MaskFor = Left$(s, 1) & "***@***" Else MaskFor = "***"
        Case Else
            keep = 2
            If Len(s) <= 4 Then keep = 1
            For i = 1 To Len(s)
                ch = Mid$(s, i, 1)
                If i > Len(s) - keep Then
                    out = out & ch
                ElseIf ch = " " Or ch = "-" Then
                    out = out & ch
                Else
                    out = out & "*"
                End If
            Next i
            MaskFor = out
    End Select
End Function

' ---- pseudonymisation key -------------------------------------
Private Function KeyBook() As Worksheet
    Dim wb As Workbook, origWb As Workbook, ks As Worksheet
    For Each wb In Workbooks
        If crtSheetExists(wb, KEY_SHEET) Then Set KeyBook = wb.Worksheets(KEY_SHEET): Exit Function
    Next wb
    Set origWb = ActiveWorkbook
    Set wb = Workbooks.Add
    Application.DisplayAlerts = False
    Do While wb.Worksheets.Count > 1
        wb.Worksheets(wb.Worksheets.Count).Delete
    Loop
    Application.DisplayAlerts = True
    Set ks = wb.Worksheets(1)
    ks.Name = KEY_SHEET
    ks.Range("A1:D1").Value = Array("Code", "Type", "Original value", "First seen at")
    ks.Range("A1:D1").Font.Bold = True
    ks.Columns(3).NumberFormat = "@"
    origWb.Activate
    Set KeyBook = ks
End Function

Private Sub LoadKey(ByVal ks As Worksheet, ByVal codes As Collection, ByVal nextNo As Collection)
    Dim n As Long, r As Long, arr As Variant, pre As String, no As Long
    n = crtLastRow(ks)
    If n < 2 Then Exit Sub
    arr = crtValues(ks.Range(ks.Cells(1, 1), ks.Cells(n, 3)))
    For r = 2 To n
        crtIdxAdd codes, CStr(arr(r, 2)) & "|" & crtKey(arr(r, 3)), r
        pre = Left$(CStr(arr(r, 1)), 2)
        no = Val(Mid$(CStr(arr(r, 1)), 4))
        If no >= crtIdx(nextNo, pre) Then
            On Error Resume Next
            nextNo.Remove "k" & pre
            On Error GoTo 0
            crtIdxAdd nextNo, pre, no + 1
        End If
    Next r
End Sub

Private Function PseudoCode(ByVal target As String, ByVal kind As String, ByVal codes As Collection, _
                            ByVal nextNo As Collection, ByVal ks As Worksheet, ByVal where As String) As String
    Dim pre As String, r As Long, no As Long, key As String
    key = kind & "|" & crtKey(target)
    r = crtIdx(codes, key)
    If r > 0 Then PseudoCode = CStr(ks.Cells(r, 1).Value): Exit Function
    Select Case kind
        Case T_PATIENT: pre = "PT"
        Case T_STAFF: pre = "ST"
        Case T_ID: pre = "ID"
        Case T_RECORD: pre = "RN"
        Case T_PHONE: pre = "PH"
        Case T_MAIL: pre = "EM"
        Case T_IBAN: pre = "IB"
        Case T_ADDRESS: pre = "AD"
        Case Else: pre = "XX"
    End Select
    no = crtIdx(nextNo, pre)
    If no = 0 Then no = 1
    On Error Resume Next
    nextNo.Remove "k" & pre
    On Error GoTo 0
    crtIdxAdd nextNo, pre, no + 1
    r = crtLastRow(ks) + 1
    ks.Cells(r, 1).Value = pre & "-" & Format$(no, "0000")
    ks.Cells(r, 2).Value = kind
    ks.Cells(r, 3).Value = target
    ks.Cells(r, 4).Value = where
    crtIdxAdd codes, key, r
    PseudoCode = pre & "-" & Format$(no, "0000")
End Function

' ---- report ----------------------------------------------------
Private Sub WriteReport(ByVal rep As Worksheet)
    Dim o() As Variant, i As Long
    ReDim o(1 To fN + 1, 1 To RC_LAST)
    o(1, RC_ACT) = "Act (x)": o(1, RC_SHEET) = "Sheet": o(1, RC_CELL) = "Cell"
    o(1, RC_HEADER) = "Column": o(1, RC_TYPE) = "Type": o(1, RC_PREVIEW) = "Preview (masked)"
    o(1, RC_WHY) = "Found by": o(1, RC_NOTE) = "Note": o(1, RC_START) = "Start"
    o(1, RC_LEN) = "Length": o(1, RC_FILL) = "Original fill": o(1, RC_RESULT) = "Result"
    For i = 1 To fN
        o(i + 1, RC_ACT) = fAct(i)
        o(i + 1, RC_SHEET) = crtAsText(fSheet(i))
        o(i + 1, RC_CELL) = fCell(i)
        o(i + 1, RC_HEADER) = crtAsText(fHdr(i))
        o(i + 1, RC_TYPE) = fType(i)
        o(i + 1, RC_PREVIEW) = crtAsText(fPrev(i))
        o(i + 1, RC_WHY) = fWhy(i)
        o(i + 1, RC_NOTE) = fNote(i)
        o(i + 1, RC_START) = fStart(i)
        o(i + 1, RC_LEN) = fLen(i)
        o(i + 1, RC_FILL) = fFill(i)
        o(i + 1, RC_RESULT) = ""
    Next i
    rep.Range(rep.Cells(1, RC_PREVIEW), rep.Cells(fN + 1, RC_PREVIEW)).NumberFormat = "@"
    rep.Range(rep.Cells(1, RC_SHEET), rep.Cells(fN + 1, RC_SHEET)).NumberFormat = "@"
    rep.Range("A1").Resize(fN + 1, RC_LAST).Value = o
    crtFormatOutput rep, fN + 1, RC_LAST
    rep.Range(rep.Cells(1, RC_START), rep.Cells(1, RC_RESULT)).EntireColumn.Hidden = True
    rep.Columns(RC_ACT).ColumnWidth = 8
    rep.Columns(RC_ACT).HorizontalAlignment = xlCenter
    On Error Resume Next
    rep.Range("A1").AddComment "Rows with an x are changed by CRT_ActOnPII. Delete the x to keep a value. " & _
                               "Ages are listed but not marked. Previews are masked."
End Sub

' Puts the original fill back on every listed cell that still has the scan colour
' (cells the user recoloured in the meantime are left alone).
Private Function RestoreFills(ByVal wb As Workbook) As Long
    Dim rep As Worksheet, n As Long, arr As Variant, r As Long, ws As Worksheet, cel As Range, a As String
    Dim clr As Double
    If Not crtSheetExists(wb, REPORT_SHEET) Then Exit Function
    Set rep = wb.Worksheets(REPORT_SHEET)
    n = crtLastRow(rep)
    If n < 2 Then Exit Function
    arr = crtValues(rep.Range(rep.Cells(1, 1), rep.Cells(n, RC_LAST)))
    On Error Resume Next
    For r = 2 To n
        a = CStr(arr(r, RC_CELL))
        If Left$(a, 1) <> "(" Then
            Set ws = Nothing
            Set ws = wb.Worksheets(CStr(arr(r, RC_SHEET)))
            If Not ws Is Nothing Then
                Set cel = Nothing
                Set cel = ws.Range(a)
                clr = -1
                If Not cel Is Nothing Then clr = cel.Interior.Color
                If clr = PII_CLR Then
                    SetFill cel, CDbl(arr(r, RC_FILL))
                    RestoreFills = RestoreFills + 1
                End If
            End If
        End If
    Next r
End Function

Private Sub SetFill(ByVal cel As Range, ByVal fill As Double)
    If fill < 0 Then
        cel.Interior.ColorIndex = xlNone
    Else
        cel.Interior.Color = CLng(fill)
    End If
End Sub

Private Function TypeCounts() As String
    Dim names As Variant, i As Long, j As Long, c As Long, s As String
    names = Array(T_ID, T_PATIENT, T_STAFF, T_RECORD, T_BIRTH, T_PHONE, T_MAIL, T_IBAN, T_ADDRESS, T_AGE, T_NOTE, T_HEADER, T_PROP)
    For i = 0 To UBound(names)
        c = 0
        For j = 1 To fN
            If fType(j) = names(i) Then c = c + 1
        Next j
        If c > 0 Then s = s & vbLf & "  " & names(i) & ": " & c
    Next i
    TypeCounts = s
End Function

' ---- before-you-send helpers -----------------------------------
Private Sub AddCheck(res() As Variant, n As Long, ByVal status As String, ByVal item As String, _
                     ByVal where As String, ByVal detail As String, ByVal todo As String)
    If n >= UBound(res, 1) Then Exit Sub
    n = n + 1
    res(n, 1) = status: res(n, 2) = item: res(n, 3) = crtAsText(where)
    res(n, 4) = crtAsText(detail): res(n, 5) = todo
End Sub

' ---- clean copy helper --------------------------------------------
Private Sub CopyColumnFormat(ByVal ws As Worksheet, ByVal os As Worksheet, vals As Variant, rows() As Long, _
                             ByVal nr As Long, ByVal srcCol As Long, ByVal dstCol As Long)
    Dim r As Long, v As Variant
    For r = 2 To nr
        v = vals(rows(r), srcCol)
        Select Case VarType(v)
            Case vbDate, vbDouble, vbCurrency, vbSingle, vbLong, vbInteger, vbDecimal
                os.Range(os.Cells(2, dstCol), os.Cells(nr, dstCol)).NumberFormat = ws.Cells(rows(r), srcCol).NumberFormat
                Exit Sub
        End Select
    Next r
End Sub
