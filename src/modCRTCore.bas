Attribute VB_Name = "modCRTCore"
Option Explicit

' ============================================================
'  Clinical Research Tools (CRT) - shared helpers
'  Import this module together with the other modCRT* modules.
'  It has no macros of its own; every CRT_ macro uses it.
'
'  Safety rules used by every macro:
'   - nothing is deleted or changed without a summary first
'   - before a change, the sheet is copied into a separate,
'     unsaved backup workbook (never into your file)
'   - each run is logged on that workbook's first sheet
' ============================================================

' ---- Settings ----------------------------------------------
Public Const CRT_TITLE As String = "Clinical Research Tools"
Public Const CRT_MAKE_BACKUP As Boolean = True
' "12.5" and "1.250" with a single dot: True = decimal point (SQL style),
' False = Turkish thousands separator (1.250 -> 1250)
Public Const CRT_DOT_IS_DECIMAL As Boolean = True

' ---- Colours (RGB as Long) ---------------------------------
Public Const CRT_CLR_DUP As Long = 49407          ' orange
Public Const CRT_CLR_OK As Long = 13561798        ' green
Public Const CRT_CLR_CHECK As Long = 10284031     ' amber
Public Const CRT_CLR_BAD As Long = 13551615       ' red
Public Const CRT_CLR_HEADER As Long = 6567967     ' dark blue

Private Const BACKUP_LOG_SHEET As String = "CRT Backup Log"

' ---- Test hooks (used only when testing outside Excel) -----
Public crtTestMode As Boolean
Public crtTestAnswers As Collection
Public crtTestPos As Long
Public crtLastMessage As String
Public crtBackupError As String


' ============================================================
'  Dialogs - all prompts go through these
' ============================================================
Public Function crtMsg(ByVal prompt As String, _
                       Optional ByVal buttons As Long = 64) As Long
    crtLastMessage = prompt
    If crtTestMode Then
        If (buttons And 7) = vbOKOnly Then
            crtMsg = vbOK
        Else
            crtMsg = CLng(crtNextAnswer(vbYes))
        End If
        Exit Function
    End If
    crtMsg = MsgBox(prompt, buttons, CRT_TITLE)
End Function

Public Function crtAskText(ByVal prompt As String, Optional ByVal defaultText As String = "") As String
    If crtTestMode Then
        crtAskText = CStr(crtNextAnswer(defaultText))
        Exit Function
    End If
    crtAskText = InputBox(prompt, CRT_TITLE, defaultText)
End Function

' Lets the user click a cell or range (also in another open workbook).
' Returns Nothing if cancelled.
Public Function crtAskRange(ByVal prompt As String, Optional ByVal defaultAddress As String = "") As Range
    Dim r As Range, a As String
    If crtTestMode Then
        a = CStr(crtNextAnswer(defaultAddress))
        If Len(a) > 0 Then Set crtAskRange = crtRangeFromText(a)
        Exit Function
    End If
    On Error Resume Next
    Set r = Application.InputBox(prompt, CRT_TITLE, defaultAddress, Type:=8)
    On Error GoTo 0
    Set crtAskRange = r
End Function

Private Function crtNextAnswer(ByVal fallback As Variant) As Variant
    crtNextAnswer = fallback
    If crtTestAnswers Is Nothing Then Exit Function
    crtTestPos = crtTestPos + 1
    If crtTestPos <= crtTestAnswers.Count Then crtNextAnswer = crtTestAnswers.Item(crtTestPos)
End Function

' "Sheet1!B2" or "B2" (active sheet)
Public Function crtRangeFromText(ByVal a As String) As Range
    Dim p As Long, sh As String
    p = InStrRev(a, "!")
    If p > 0 Then
        sh = Replace(Left$(a, p - 1), "'", "")
        Set crtRangeFromText = ActiveWorkbook.Worksheets(sh).Range(Mid$(a, p + 1))
    Else
        Set crtRangeFromText = ActiveSheet.Range(a)
    End If
End Function


' ============================================================
'  Speed switches
' ============================================================
Public Sub crtFast(ByVal onOff As Boolean)
    On Error Resume Next
    Application.ScreenUpdating = Not onOff
    Application.EnableEvents = Not onOff
    If onOff Then
        Application.Calculation = xlCalculationManual
    Else
        Application.Calculation = xlCalculationAutomatic
    End If
    Application.StatusBar = False
End Sub

Public Sub crtStatus(ByVal text As String)
    On Error Resume Next
    Application.StatusBar = text
End Sub


' ============================================================
'  Backup and log (kept in a separate unsaved workbook)
' ============================================================
Public Sub crtBackupSheet(ByVal ws As Worksheet, ByVal macroName As String)
    Dim bk As Workbook, origWb As Workbook, origWs As Object, nm As String
    If Not CRT_MAKE_BACKUP Then Exit Sub
    On Error GoTo NoBackup
    Set origWb = ActiveWorkbook
    Set origWs = ActiveSheet
    Set bk = crtBackupBook()
    ws.Copy After:=bk.Sheets(bk.Sheets.Count)
    nm = Left$(ws.Name, 22) & " " & Format$(Now, "hhnnss")
    nm = crtValidSheetName(nm)
    On Error Resume Next
    bk.Sheets(bk.Sheets.Count).Name = nm
    On Error GoTo NoBackup
    crtLog macroName, ws, "Backup copy: " & bk.Sheets(bk.Sheets.Count).Name
    origWb.Activate
    origWs.Activate
    Exit Sub
NoBackup:
    crtBackupError = Err.Description
    On Error Resume Next
    If Not origWb Is Nothing Then origWb.Activate
    If Not origWs Is Nothing Then origWs.Activate
End Sub

Public Sub crtLog(ByVal macroName As String, ByVal ws As Object, ByVal detail As String)
    Dim bk As Workbook, lg As Worksheet, r As Long, wsName As String, wbName As String
    If Not CRT_MAKE_BACKUP Then Exit Sub
    On Error Resume Next
    Set bk = crtBackupBook()
    If bk Is Nothing Then Exit Sub
    Set lg = bk.Worksheets(BACKUP_LOG_SHEET)
    r = lg.Cells(lg.Rows.Count, 1).End(xlUp).Row + 1
    If Not ws Is Nothing Then wsName = ws.Name: wbName = ws.Parent.Name
    lg.Cells(r, 1).Value = Now
    lg.Cells(r, 2).Value = wbName
    lg.Cells(r, 3).Value = wsName
    lg.Cells(r, 4).Value = macroName
    lg.Cells(r, 5).Value = detail
End Sub

Private Function crtBackupBook() As Workbook
    Dim wb As Workbook, origWb As Workbook, lg As Worksheet
    For Each wb In Workbooks
        If crtSheetExists(wb, BACKUP_LOG_SHEET) Then Set crtBackupBook = wb: Exit Function
    Next wb
    Set origWb = ActiveWorkbook
    Set wb = Workbooks.Add
    Do While wb.Worksheets.Count > 1
        Application.DisplayAlerts = False
        wb.Worksheets(wb.Worksheets.Count).Delete
        Application.DisplayAlerts = True
    Loop
    Set lg = wb.Worksheets(1)
    lg.Name = BACKUP_LOG_SHEET
    lg.Range("A1:E1").Value = Array("Time", "Workbook", "Sheet", "Macro", "Detail")
    lg.Range("A1:E1").Font.Bold = True
    lg.Columns(1).NumberFormat = "dd.mm.yyyy hh:mm:ss"
    On Error Resume Next
    lg.Range("A1").AddComment "Unsaved backup copies made by Clinical Research Tools. " & _
                              "Close without saving when you no longer need them."
    On Error GoTo 0
    If Not origWb Is Nothing Then origWb.Activate
    Set crtBackupBook = wb
End Function


' ============================================================
'  Sheet and table helpers
' ============================================================
Public Function crtLastRow(ByVal ws As Worksheet) As Long
    Dim f As Range
    On Error Resume Next
    Set f = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, _
                          LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    On Error GoTo 0
    If Not f Is Nothing Then
        crtLastRow = f.Row
    Else
        If Application.WorksheetFunction.CountA(ws.Cells(1, 1)) > 0 Then crtLastRow = 1
    End If
End Function

Public Function crtLastCol(ByVal ws As Worksheet) As Long
    Dim f As Range
    On Error Resume Next
    Set f = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, _
                          LookAt:=xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    On Error GoTo 0
    If Not f Is Nothing Then
        crtLastCol = f.Column
    Else
        If Application.WorksheetFunction.CountA(ws.Cells(1, 1)) > 0 Then crtLastCol = 1
    End If
End Function

' The header row = the row (within the first 30) with the most text cells
Public Function crtHeaderRow(ByVal ws As Worksheet) As Long
    Dim r As Long, c As Long, lastC As Long, maxR As Long, n As Long, best As Long
    Dim v As Variant
    lastC = crtLastCol(ws): maxR = crtLastRow(ws)
    If maxR = 0 Or lastC = 0 Then Exit Function
    If maxR > 30 Then maxR = 30
    For r = 1 To maxR
        n = 0
        For c = 1 To lastC
            v = ws.Cells(r, c).Value
            If VarType(v) = vbString Then
                If Len(Trim$(v)) > 0 Then n = n + 1
            End If
        Next c
        If n > best Then best = n: crtHeaderRow = r
    Next r
End Function

' Header row, last row and last column of the table on a sheet
Public Function crtTable(ByVal ws As Worksheet, ByRef hdrRow As Long, _
                         ByRef lastR As Long, ByRef lastC As Long) As Boolean
    lastR = crtLastRow(ws)
    lastC = crtLastCol(ws)
    If lastR = 0 Or lastC = 0 Then Exit Function
    hdrRow = crtHeaderRow(ws)
    If hdrRow = 0 Then hdrRow = 1
    crtTable = True
End Function

' First column whose header matches one of the aliases ("A|B|C").
' Exact match first, then "header contains alias".
Public Function crtFindCol(ByVal ws As Worksheet, ByVal hdrRow As Long, ByVal lastC As Long, _
                           ByVal aliases As String) As Long
    Dim a As Variant, c As Long, h As String, pass As Long
    For pass = 1 To 2
        For Each a In Split(aliases, "|")
            For c = 1 To lastC
                h = crtKey(ws.Cells(hdrRow, c).Value)
                If Len(h) > 0 Then
                    If pass = 1 Then
                        If h = crtKey(a) Then crtFindCol = c: Exit Function
                    Else
                        If InStr(1, h, crtKey(a), vbBinaryCompare) > 0 Then crtFindCol = c: Exit Function
                    End If
                End If
            Next c
        Next a
    Next pass
End Function

Public Function crtSheetExists(ByVal wb As Workbook, ByVal nm As String) As Boolean
    Dim sh As Object
    For Each sh In wb.Sheets
        If StrComp(sh.Name, nm, vbTextCompare) = 0 Then crtSheetExists = True: Exit Function
    Next sh
End Function

' Valid sheet name (max 31 chars, no : \ / ? * [ ])
Public Function crtValidSheetName(ByVal s As String) As String
    Dim ch As Variant
    For Each ch In Array(":", "\", "/", "?", "*", "[", "]")
        s = Replace(s, ch, "_")
    Next ch
    s = Trim$(s)
    Do While Left$(s, 1) = "'": s = Mid$(s, 2): Loop
    Do While Right$(s, 1) = "'": s = Left$(s, Len(s) - 1): Loop
    If Len(s) = 0 Then s = "Sheet"
    crtValidSheetName = Left$(s, 31)
End Function

' Valid name that is not used yet in the workbook
Public Function crtUniqueSheetName(ByVal wb As Workbook, ByVal want As String) As String
    Dim s As String, cand As String, sfx As String, n As Long
    s = crtValidSheetName(want)
    cand = s: n = 1
    Do While crtSheetExists(wb, cand)
        n = n + 1
        sfx = " (" & n & ")"
        cand = Left$(s, 31 - Len(sfx)) & sfx
    Loop
    crtUniqueSheetName = cand
End Function

' New sheet at the end of the workbook; replaces an existing one of that name after asking
Public Function crtNewSheet(ByVal wb As Workbook, ByVal nm As String, _
                            Optional ByVal askBeforeReplace As Boolean = True) As Worksheet
    Dim ws As Worksheet
    nm = crtValidSheetName(nm)
    If crtSheetExists(wb, nm) Then
        If askBeforeReplace Then
            If crtMsg("A sheet named """ & nm & """ already exists. Replace it?", _
                      vbQuestion + vbYesNo) <> vbYes Then Exit Function
        End If
        Application.DisplayAlerts = False
        wb.Sheets(nm).Delete
        Application.DisplayAlerts = True
    End If
    Set ws = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    ws.Name = nm
    Set crtNewSheet = ws
End Function

' Bold header, filter, frozen header row, sensible widths
Public Sub crtFormatOutput(ByVal ws As Worksheet, ByVal lastR As Long, ByVal lastC As Long)
    Dim c As Long
    On Error Resume Next
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, lastC))
        .Font.Bold = True
        .Font.Color = vbWhite
        .Interior.Color = CRT_CLR_HEADER
    End With
    If lastR > 1 Then ws.Range(ws.Cells(1, 1), ws.Cells(lastR, lastC)).AutoFilter
    ws.Range(ws.Cells(1, 1), ws.Cells(1, lastC)).EntireColumn.AutoFit
    For c = 1 To lastC
        If ws.Columns(c).ColumnWidth > 60 Then ws.Columns(c).ColumnWidth = 60
    Next c
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
    ws.Range("A1").Select
End Sub

' Rows of a 2-D array returned by Range.Value, also for a single cell
Public Function crtValues(ByVal rng As Range) As Variant
    Dim v As Variant, one As Variant
    v = rng.Value
    If Not IsArray(v) Then
        one = v
        ReDim v(1 To 1, 1 To 1)
        v(1, 1) = one
    End If
    crtValues = v
End Function


' ============================================================
'  Text helpers
' ============================================================
' Collapse spaces, remove non-breaking/zero-width spaces, tabs and line breaks
Public Function crtCleanText(ByVal s As String) As String
    s = Replace(s, ChrW(160), " ")
    s = Replace(s, ChrW(8203), "")
    s = Replace(s, ChrW(65279), "")
    s = Replace(s, vbTab, " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    crtCleanText = Trim$(s)
End Function

' Matching key: cleaned, upper case, Turkish letters folded to ASCII
' ("Islem Adi", "ISLEM ADI" and the Turkish spelling all give the same key)
Public Function crtKey(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    s = crtCleanText(CStr(v))
    s = Replace(s, ChrW(305), "i")    ' dotless i
    s = Replace(s, ChrW(304), "I")    ' dotted capital I
    s = Replace(s, ChrW(351), "s"): s = Replace(s, ChrW(350), "S")
    s = Replace(s, ChrW(287), "g"): s = Replace(s, ChrW(286), "G")
    s = Replace(s, ChrW(252), "u"): s = Replace(s, ChrW(220), "U")
    s = Replace(s, ChrW(246), "o"): s = Replace(s, ChrW(214), "O")
    s = Replace(s, ChrW(231), "c"): s = Replace(s, ChrW(199), "C")
    s = Replace(s, ChrW(226), "a"): s = Replace(s, ChrW(194), "A")
    s = Replace(s, ChrW(238), "i"): s = Replace(s, ChrW(206), "I")
    s = Replace(s, ChrW(251), "u"): s = Replace(s, ChrW(219), "U")
    s = Replace(s, ChrW(775), "")      ' combining dot (from some exports)
    crtKey = UCase$(s)
End Function

' Header names that hold codes or identifiers: never convert these to numbers
Public Function crtIsCodeHeader(ByVal h As Variant) As Boolean
    Dim k As String, w As Variant
    k = crtKey(h)
    If Len(k) = 0 Then Exit Function
    If Right$(k, 2) = "ID" Or Right$(k, 3) = " NO" Or Right$(k, 3) = ".NO" Or k = "NO" Then
        crtIsCodeHeader = True: Exit Function
    End If
    For Each w In Array("KOD", "CODE", "NUMARA", "NUMBER", " NO ", "NO.", "TCKN", "KIMLIK", _
                        "IBAN", "HESAP", "TELEFON", "PHONE", "GSM", "BARKOD", "BARCODE", "POSTA")
        If InStr(1, " " & k & " ", w, vbBinaryCompare) > 0 Then crtIsCodeHeader = True: Exit Function
    Next w
End Function


' ============================================================
'  Number and date parsing for text exported from SQL / Excel
' ============================================================
' "1.234,56" "1,234.56" "12,5" "12.5" "1.250.000" "-7" -> number
' Text with a leading zero ("007") is treated as a code and refused.
Public Function crtParseNumber(ByVal s As String, ByRef d As Double) As Boolean
    Dim t As String, i As Long, ch As String, neg As Boolean
    Dim nDot As Long, nCom As Long, lastDot As Long, lastCom As Long

    t = Replace(crtCleanText(s), " ", "")
    If Len(t) = 0 Or Len(t) > 18 Then Exit Function
    If Left$(t, 1) = "-" Then neg = True: t = Mid$(t, 2)
    If Len(t) = 0 Then Exit Function

    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If ch = "." Then
            nDot = nDot + 1: lastDot = i
        ElseIf ch = "," Then
            nCom = nCom + 1: lastCom = i
        ElseIf Not (ch Like "#") Then
            Exit Function
        End If
    Next i
    If Not (Left$(t, 1) Like "#") Or Not (Right$(t, 1) Like "#") Then Exit Function
    If Len(t) > 1 And Left$(t, 1) = "0" And (Mid$(t, 2, 1) Like "#") Then Exit Function

    If nDot > 0 And nCom > 0 Then
        If lastCom > lastDot Then                       ' 1.234,56
            If nCom > 1 Then Exit Function
            If Not crtGroupsOk(Left$(t, lastCom - 1), ".") Then Exit Function
            t = Replace(t, ".", ""): t = Replace(t, ",", ".")
        Else                                            ' 1,234.56
            If nDot > 1 Then Exit Function
            If Not crtGroupsOk(Left$(t, lastDot - 1), ",") Then Exit Function
            t = Replace(t, ",", "")
        End If
    ElseIf nCom > 1 Then                                ' 1,234,567
        If Not crtGroupsOk(t, ",") Then Exit Function
        t = Replace(t, ",", "")
    ElseIf nCom = 1 Then                                ' 12,5
        t = Replace(t, ",", ".")
    ElseIf nDot > 1 Then                                ' 1.234.567
        If Not crtGroupsOk(t, ".") Then Exit Function
        t = Replace(t, ".", "")
    ElseIf nDot = 1 Then                                ' 12.5 or 1.250
        If Not CRT_DOT_IS_DECIMAL And Len(t) - lastDot = 3 Then t = Replace(t, ".", "")
    End If

    d = Val(t)
    If neg Then d = -d
    crtParseNumber = True
End Function

' "1.234.567": every group after the first has exactly 3 digits
Private Function crtGroupsOk(ByVal t As String, ByVal sep As String) As Boolean
    Dim parts() As String, i As Long
    parts = Split(t, sep)
    If Len(parts(0)) = 0 Or Len(parts(0)) > 3 Then Exit Function
    For i = 1 To UBound(parts)
        If Len(parts(i)) <> 3 Then Exit Function
    Next i
    crtGroupsOk = True
End Function

' "dd.mm.yyyy", "dd/mm/yyyy", "dd-mm-yyyy", "yyyy-mm-dd", each optionally with " hh:mm[:ss]"
Public Function crtParseDate(ByVal s As String, ByRef d As Date) As Boolean
    Dim t As String, dpart As String, tpart As String, p() As String, tp() As String
    Dim yy As Long, mm As Long, dd As Long, hh As Long, mi As Long, ss As Long, sp As Long

    t = crtCleanText(s)
    If Len(t) < 8 Or Len(t) > 19 Then Exit Function
    sp = InStr(t, " ")
    If sp > 0 Then dpart = Left$(t, sp - 1): tpart = Mid$(t, sp + 1) Else dpart = t
    dpart = Replace(Replace(dpart, "/", "."), "-", ".")
    p = Split(dpart, ".")
    If UBound(p) <> 2 Then Exit Function
    If Not (IsAllDigits(p(0)) And IsAllDigits(p(1)) And IsAllDigits(p(2))) Then Exit Function

    If Len(p(0)) = 4 Then
        yy = CLng(p(0)): mm = CLng(p(1)): dd = CLng(p(2))
    ElseIf Len(p(2)) = 4 Then
        dd = CLng(p(0)): mm = CLng(p(1)): yy = CLng(p(2))
    Else
        Exit Function
    End If
    If yy < 1900 Or yy > 2100 Or mm < 1 Or mm > 12 Or dd < 1 Or dd > 31 Then Exit Function
    If Day(DateSerial(yy, mm, dd)) <> dd Then Exit Function

    If Len(tpart) > 0 Then
        tp = Split(tpart, ":")
        If UBound(tp) < 1 Or UBound(tp) > 2 Then Exit Function
        If Not (IsAllDigits(tp(0)) And IsAllDigits(tp(1))) Then Exit Function
        hh = CLng(tp(0)): mi = CLng(tp(1))
        If UBound(tp) = 2 Then
            If Not IsAllDigits(tp(2)) Then Exit Function
            ss = CLng(tp(2))
        End If
        If hh > 23 Or mi > 59 Or ss > 59 Then Exit Function
    End If
    d = DateSerial(yy, mm, dd) + TimeSerial(hh, mi, ss)
    crtParseDate = True
End Function

Public Function IsAllDigits(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        If Not (Mid$(s, i, 1) Like "#") Then Exit Function
    Next i
    IsAllDigits = True
End Function

' Text that Excel would turn into something else when typed in (number, date, formula)
Public Function crtNeedsTextGuard(ByVal s As String) As Boolean
    Dim f As String, d As Double, dt As Date
    If Len(s) = 0 Then Exit Function
    f = Left$(s, 1)
    If f = "=" Or f = "+" Or f = "-" Or f = "@" Then crtNeedsTextGuard = True: Exit Function
    If IsNumeric(s) Then crtNeedsTextGuard = True: Exit Function
    If crtParseNumber(s, d) Or crtParseDate(s, dt) Then crtNeedsTextGuard = True: Exit Function
    If IsAllDigits(Replace(Replace(Replace(s, ".", ""), "/", ""), "-", "")) Then crtNeedsTextGuard = True
End Function

' Value to write back for a text that must stay text
Public Function crtAsText(ByVal s As String) As Variant
    If crtNeedsTextGuard(s) Then crtAsText = "'" & s Else crtAsText = s
End Function


' ============================================================
'  Small key -> index map built on a Collection
' ============================================================
Public Function crtIdx(ByVal map As Collection, ByVal key As String) As Long
    On Error Resume Next
    crtIdx = map("k" & key)
    If Err.Number <> 0 Then crtIdx = 0
    Err.Clear
End Function

Public Sub crtIdxAdd(ByVal map As Collection, ByVal key As String, ByVal idx As Long)
    On Error Resume Next
    map.Add idx, "k" & key
End Sub

' Column letter(s) for a column number
Public Function crtColLetter(ByVal c As Long) As String
    Dim s As String
    Do While c > 0
        s = Chr$(65 + ((c - 1) Mod 26)) & s
        c = (c - 1) \ 26
    Loop
    crtColLetter = s
End Function

' List shortener for messages
Public Function crtShortList(ByVal items As String, Optional ByVal maxItems As Long = 25) As String
    Dim p() As String, i As Long, s As String
    If Len(items) = 0 Then Exit Function
    p = Split(items, vbLf)
    For i = 0 To UBound(p)
        If i >= maxItems Then
            s = s & vbLf & "  ... and " & (UBound(p) - i + 1) & " more"
            Exit For
        End If
        s = s & vbLf & "  " & p(i)
    Next i
    crtShortList = s
End Function

Public Function crtAppendLine(ByVal list As String, ByVal item As String) As String
    If Len(list) = 0 Then crtAppendLine = item Else crtAppendLine = list & vbLf & item
End Function

' ============================================================
'  Value helpers
' ============================================================
' Value that never raises an error when turned into text
Public Function crtSafe(ByVal v As Variant) As Variant
    If IsError(v) Then
        crtSafe = "#ERROR"
    ElseIf IsNull(v) Then
        crtSafe = ""
    Else
        crtSafe = v
    End If
End Function

' Empty, spaces only or the text "NULL"
Public Function IsBlankValue(ByVal v As Variant) As Boolean
    Dim t As String
    If IsError(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then IsBlankValue = True: Exit Function
    If VarType(v) = vbString Then
        t = crtCleanText(v)
        If Len(t) = 0 Then
            IsBlankValue = True
        ElseIf UCase$(t) = "NULL" Then
            IsBlankValue = True
        End If
    End If
End Function

Public Function crtFindColExact(ByVal ws As Worksheet, ByVal hdrRow As Long, ByVal lastC As Long, _
                                ByVal header As String) As Long
    Dim c As Long, k As String
    k = crtKey(header)
    For c = 1 To lastC
        If crtKey(ws.Cells(hdrRow, c).Value) = k Then crtFindColExact = c: Exit Function
    Next c
End Function

' A fresh 1-based array (each call returns a new one)
Public Function crtNewArray(ByVal n As Long) As Variant
    Dim a() As Variant
    ReDim a(1 To n)
    crtNewArray = a
End Function

' Sheet that holds a range (also works around LibreOffice, where
' Range.Worksheet.Parent can come back empty)
Public Function crtSheetOf(ByVal rng As Range) As Worksheet
    Dim ws As Worksheet, p As Object
    Set ws = rng.Worksheet
    On Error Resume Next
    Set p = ws.Parent
    On Error GoTo 0
    If p Is Nothing Then Set ws = ActiveWorkbook.Worksheets(ws.Name)
    Set crtSheetOf = ws
End Function

' Workbook that holds a sheet (falls back to the active workbook if the
' link is missing, which happens in LibreOffice)
Public Function crtBookOf(ByVal ws As Worksheet) As Workbook
    Dim wb As Object
    On Error Resume Next
    Set wb = ws.Parent
    On Error GoTo 0
    If wb Is Nothing Then Set wb = ActiveWorkbook
    Set crtBookOf = wb
End Function
