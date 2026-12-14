Attribute VB_Name = "modCRTClean"
Option Explicit

' ============================================================
'  Clinical Research Tools - clean-up macros
'  Needs modCRTCore.
'
'  CRT_TrimNormalise      tidy text, blank "NULL", text numbers/dates -> real ones
'  CRT_SlimTable          remove empty / same-value columns, empty rows, totals row
'  CRT_SaveColumnProfile  remember the columns (and order) of this table
'  CRT_ApplyColumnProfile keep only a saved profile's columns, in its order
'  CRT_UnmergeAndFill     unmerge cells, optionally repeat the value in each cell
'  CRT_FillDownBlanks     fill empty cells from the cell above (selected columns)
'  CRT_MoveRowsByColour   move rows with a chosen fill colour to "Removed rows"
'  CRT_HighlightDuplicates  mark lines repeated on the chosen key columns
'  CRT_ClearHighlights    remove the duplicate marks again
' ============================================================

Private Const DUP_COL_HEADER As String = "Duplicate check"
Private Const REMOVED_SHEET As String = "Removed rows"
Private failMsg As String


' ============================================================
'  Trim & Normalise
' ============================================================
Public Sub CRT_TrimNormalise()
    Const MACRO As String = "Trim & Normalise"
    Dim ws As Worksheet, hdrRow As Long, lastR As Long, lastC As Long
    Dim r1 As Long, r2 As Long, c1 As Long, c2 As Long, c As Long, i As Long, n As Long
    Dim dataStart As Long, vals As Variant, frm As Variant, newCol As Variant
    Dim allNew() As Variant, colHasFormula() As Boolean, colDateFmt() As String
    Dim v As Variant, cs As String, d As Double, dt As Date, hdrText As String
    Dim nStr As Long, nNum As Long, nDate As Long, hasTime As Boolean
    Dim isCode As Boolean, doNum As Boolean, doDate As Boolean
    Dim cntClean As Long, cntNull As Long, cntNum As Long, cntDate As Long, cntHdr As Long
    Dim numCols As String, dateCols As String, codeCols As String, msg As String
    Dim colNum As Long, colDate As Long

    Set ws = ActiveSheet
    If Not crtTable(ws, hdrRow, lastR, lastC) Then crtMsg "This sheet is empty.", vbExclamation: Exit Sub
    crtWorkArea ws, hdrRow, lastR, lastC, r1, r2, c1, c2

    ReDim allNew(c1 To c2)
    ReDim colHasFormula(c1 To c2)
    ReDim colDateFmt(c1 To c2)
    dataStart = r1
    If dataStart <= hdrRow Then dataStart = hdrRow + 1

    crtStatus "Trim & Normalise: checking columns..."
    For c = c1 To c2
        hdrText = crtCleanText(CStr(crtSafe(ws.Cells(hdrRow, c).Value)))
        If dataStart <= r2 Then
            vals = crtValues(ws.Range(ws.Cells(dataStart, c), ws.Cells(r2, c)))
            frm = crtFormulas(ws.Range(ws.Cells(dataStart, c), ws.Cells(r2, c)))
            n = UBound(vals, 1)

            ' -- what kind of text does this column hold?
            nStr = 0: nNum = 0: nDate = 0: hasTime = False
            For i = 1 To n
                If Not IsFormulaText(frm(i, 1)) And VarType(vals(i, 1)) = vbString Then
                    cs = crtCleanText(vals(i, 1))
                    If Len(cs) > 0 And UCase$(cs) <> "NULL" Then
                        nStr = nStr + 1
                        If crtParseNumber(cs, d) Then nNum = nNum + 1
                        If crtParseDate(cs, dt) Then
                            nDate = nDate + 1
                            If dt <> Int(dt) Then hasTime = True
                        End If
                    End If
                ElseIf IsFormulaText(frm(i, 1)) Then
                    colHasFormula(c) = True
                End If
            Next i
            isCode = crtIsCodeHeader(hdrText)
            doNum = (Not isCode) And nStr > 0 And nNum >= 0.9 * nStr
            doDate = (Not doNum) And nStr > 0 And nDate >= 0.9 * nStr
            If isCode And nNum > 0 Then codeCols = crtAppendLine(codeCols, hdrText)

            ' -- build the new values
            newCol = crtNewArray(n)
            colNum = 0: colDate = 0
            For i = 1 To n
                v = vals(i, 1)
                newCol(i) = v
                If Not IsFormulaText(frm(i, 1)) And VarType(v) = vbString Then
                    cs = crtCleanText(v)
                    If UCase$(cs) = "NULL" Then
                        newCol(i) = Empty: cntNull = cntNull + 1
                    ElseIf doNum And crtParseNumber(cs, d) Then
                        newCol(i) = d: colNum = colNum + 1
                    ElseIf doDate And crtParseDate(cs, dt) Then
                        newCol(i) = dt: colDate = colDate + 1
                    Else
                        newCol(i) = cs
                        If cs <> v Then cntClean = cntClean + 1
                    End If
                End If
            Next i
            If colNum > 0 Then numCols = crtAppendLine(numCols, hdrText & " (" & colNum & ")")
            If colDate > 0 Then
                dateCols = crtAppendLine(dateCols, hdrText & " (" & colDate & ")")
                If hasTime Then colDateFmt(c) = "dd.mm.yyyy hh:mm" Else colDateFmt(c) = "dd.mm.yyyy"
            End If
            cntNum = cntNum + colNum: cntDate = cntDate + colDate
            allNew(c) = newCol
        End If
        If r1 <= hdrRow Then
            If VarType(ws.Cells(hdrRow, c).Value) = vbString Then
                If hdrText <> ws.Cells(hdrRow, c).Value Then cntHdr = cntHdr + 1
            End If
        End If
    Next c
    crtStatus ""

    If cntClean + cntNull + cntNum + cntDate + cntHdr = 0 Then
        crtMsg "Nothing to change: the text in this range is already clean.", vbInformation
        Exit Sub
    End If

    msg = "Range: rows " & r1 & "-" & r2 & ", columns " & crtColLetter(c1) & "-" & crtColLetter(c2) & _
          " (header row " & hdrRow & ")" & vbLf & vbLf
    If cntClean + cntHdr > 0 Then msg = msg & "- " & (cntClean + cntHdr) & " text cell(s) tidied (extra or non-breaking spaces, line breaks)" & vbLf
    If cntNull > 0 Then msg = msg & "- " & cntNull & " ""NULL"" value(s) blanked" & vbLf
    If cntNum > 0 Then msg = msg & "- Text numbers turned into numbers in:" & crtShortList(numCols, 12) & vbLf
    If cntDate > 0 Then msg = msg & "- Text dates turned into dates in:" & crtShortList(dateCols, 12) & vbLf
    If Len(codeCols) > 0 Then msg = msg & "- Left as text (code / ID columns):" & crtShortList(codeCols, 12) & vbLf
    msg = msg & vbLf & "Apply these changes? A backup copy of the sheet is made first."
    If crtMsg(msg, vbQuestion + vbYesNo) <> vbYes Then Exit Sub

    crtBackupSheet ws, MACRO
    crtFast True
    On Error GoTo Fail
    For c = c1 To c2
        If r1 <= hdrRow Then
            If VarType(ws.Cells(hdrRow, c).Value) = vbString Then
                hdrText = crtCleanText(ws.Cells(hdrRow, c).Value)
                If hdrText <> ws.Cells(hdrRow, c).Value Then ws.Cells(hdrRow, c).Value = crtAsText(hdrText)
            End If
        End If
        If dataStart <= r2 Then
            WriteColumn ws, dataStart, r2, c, allNew(c), colHasFormula(c)
            If Len(colDateFmt(c)) > 0 Then _
                ws.Range(ws.Cells(dataStart, c), ws.Cells(r2, c)).NumberFormat = colDateFmt(c)
        End If
    Next c
    crtFast False
    crtLog MACRO, ws, cntClean + cntHdr & " tidied, " & cntNull & " NULL, " & cntNum & " numbers, " & cntDate & " dates"
    crtMsg "Done." & vbLf & (cntClean + cntHdr) & " tidied, " & cntNull & " NULL blanked, " & _
           cntNum & " numbers and " & cntDate & " dates converted.", vbInformation
    Exit Sub
Fail:
    failMsg = Err.Description
    crtFast False
    crtMsg "Stopped: " & failMsg & vbLf & "A backup copy of the sheet is in the separate backup workbook (see its ""CRT Backup Log"" sheet).", vbExclamation
End Sub

' Write one column back. Text that Excel would reinterpret stays text.
Private Sub WriteColumn(ByVal ws As Worksheet, ByVal rTop As Long, ByVal rBot As Long, ByVal c As Long, _
                        ByVal newCol As Variant, ByVal hasFormula As Boolean)
    Dim rng As Range, outArr() As Variant, i As Long, n As Long, cell As Range, isText As Boolean
    Set rng = ws.Range(ws.Cells(rTop, c), ws.Cells(rBot, c))
    n = rBot - rTop + 1
    isText = (CStr(crtSafe(rng.NumberFormat)) = "@")
    If Not hasFormula And Not IsNull(rng.NumberFormat) Then
        ReDim outArr(1 To n, 1 To 1)
        For i = 1 To n
            If VarType(newCol(i)) = vbString And Not isText Then
                outArr(i, 1) = crtAsText(newCol(i))
            Else
                outArr(i, 1) = newCol(i)
            End If
        Next i
        rng.Value = outArr
        For i = 1 To n                              ' make sure blanked cells are really empty
            If IsEmpty(newCol(i)) Then
                If Not IsEmpty(rng.Cells(i, 1).Value) Then rng.Cells(i, 1).ClearContents
            End If
        Next i
    Else
        For i = 1 To n
            Set cell = rng.Cells(i, 1)
            If Not cell.HasFormula Then
                If Not SameValue(cell.Value, newCol(i)) Then
                    If IsEmpty(newCol(i)) Then
                        cell.ClearContents
                    ElseIf VarType(newCol(i)) = vbString And cell.NumberFormat <> "@" Then
                        cell.Value = crtAsText(newCol(i))
                    Else
                        cell.Value = newCol(i)
                    End If
                End If
            End If
        Next i
    End If
End Sub


' ============================================================
'  Slim Table
' ============================================================
Public Sub CRT_SlimTable()
    Const MACRO As String = "Slim Table"
    Dim ws As Worksheet, hdrRow As Long, lastR As Long, lastC As Long
    Dim arr As Variant, r As Long, c As Long, nRows As Long, lastData As Long
    Dim totalsRow As Long, nText As Long, nNum As Long
    Dim isEmptyCol() As Boolean, isConstCol() As Boolean, isEmptyRow() As Boolean
    Dim firstKey As String, k As String, allSame As Boolean, blanks As Long
    Dim emptyList As String, constList As String, nEmptyCols As Long, nConstCols As Long, nEmptyRows As Long
    Dim msg As String, ans As Long, removeAll As Boolean, hdr As String
    Dim delCols As Long, delRows As Long, blockEnd As Long

    Set ws = ActiveSheet
    If Not crtTable(ws, hdrRow, lastR, lastC) Then crtMsg "This sheet is empty.", vbExclamation: Exit Sub
    If lastR <= hdrRow Then crtMsg "No data rows below the header row (" & hdrRow & ").", vbExclamation: Exit Sub

    arr = crtValues(ws.Range(ws.Cells(hdrRow, 1), ws.Cells(lastR, lastC)))
    nRows = lastR - hdrRow                       ' data rows; arr row i+1 = sheet row hdrRow+i

    ' A last row with numbers but no text, under rows that do have text, is a totals row
    If nRows >= 2 Then
        nText = 0: nNum = 0
        For c = 1 To lastC
            If VarType(arr(nRows + 1, c)) = vbString Then
                If Len(Trim$(arr(nRows + 1, c))) > 0 Then nText = nText + 1
            ElseIf IsNumeric(arr(nRows + 1, c)) And Not IsEmpty(arr(nRows + 1, c)) Then
                nNum = nNum + 1
            End If
        Next c
        If nText = 0 And nNum > 0 And RowTextCount(arr, nRows, lastC) > 0 Then totalsRow = lastR
    End If
    lastData = nRows
    If totalsRow > 0 Then lastData = nRows - 1

    ReDim isEmptyCol(1 To lastC): ReDim isConstCol(1 To lastC): ReDim isEmptyRow(1 To nRows)
    For r = 1 To nRows
        isEmptyRow(r) = True
        For c = 1 To lastC
            If Not IsBlankValue(arr(r + 1, c)) Then isEmptyRow(r) = False: Exit For
        Next c
        If isEmptyRow(r) Then nEmptyRows = nEmptyRows + 1
    Next r

    For c = 1 To lastC
        hdr = crtCleanText(CStr(crtSafe(arr(1, c))))
        If Len(hdr) = 0 Then hdr = "(column " & crtColLetter(c) & ")"
        blanks = 0: allSame = True: firstKey = vbNullChar
        For r = 1 To lastData
            If Not isEmptyRow(r) Then
                If IsBlankValue(arr(r + 1, c)) Then
                    blanks = blanks + 1
                Else
                    k = ValueKey(arr(r + 1, c))
                    If firstKey = vbNullChar Then
                        firstKey = k
                    ElseIf k <> firstKey Then
                        allSame = False
                    End If
                End If
            End If
        Next r
        If firstKey = vbNullChar Then
            isEmptyCol(c) = True: nEmptyCols = nEmptyCols + 1
            emptyList = crtAppendLine(emptyList, hdr)
        ElseIf allSame And blanks = 0 And (lastData - nEmptyRows) >= 2 Then
            isConstCol(c) = True: nConstCols = nConstCols + 1
            constList = crtAppendLine(constList, hdr & " = " & Left$(ShowValue(arr, lastData, c, isEmptyRow), 40))
        End If
    Next c

    If nEmptyCols + nConstCols + nEmptyRows = 0 And totalsRow = 0 Then
        crtMsg "Nothing to remove: no empty columns, same-value columns, empty rows or totals row found.", vbInformation
        Exit Sub
    End If

    msg = "Table: header row " & hdrRow & ", " & nRows & " data rows, " & lastC & " columns." & vbLf & vbLf
    If nEmptyCols > 0 Then msg = msg & "EMPTY columns (" & nEmptyCols & "):" & crtShortList(emptyList, 15) & vbLf & vbLf
    If nConstCols > 0 Then msg = msg & "SAME VALUE in every row (" & nConstCols & "):" & crtShortList(constList, 15) & vbLf & vbLf
    If nEmptyRows > 0 Then msg = msg & "Empty rows: " & nEmptyRows & vbLf
    If totalsRow > 0 Then msg = msg & "Totals row: row " & totalsRow & " (numbers only, no text)" & vbLf
    msg = msg & vbLf & "YES = remove everything listed" & vbLf & _
                       "NO = remove only empty columns and empty rows" & vbLf & _
                       "CANCEL = change nothing" & vbLf & "A backup copy of the sheet is made first."
    ans = crtMsg(msg, vbQuestion + vbYesNoCancel)
    If ans = vbCancel Then Exit Sub
    removeAll = (ans = vbYes)

    crtBackupSheet ws, MACRO
    crtFast True
    On Error GoTo Fail
    ' rows first (bottom-up, in blocks)
    r = lastR
    Do While r > hdrRow
        If ShouldDeleteRow(r, hdrRow, isEmptyRow, totalsRow, removeAll) Then
            blockEnd = r
            Do While r - 1 > hdrRow
                If Not ShouldDeleteRow(r - 1, hdrRow, isEmptyRow, totalsRow, removeAll) Then Exit Do
                r = r - 1
            Loop
            ws.Rows(r & ":" & blockEnd).Delete
            delRows = delRows + (blockEnd - r + 1)
        End If
        r = r - 1
    Loop
    ' then columns, right to left
    For c = lastC To 1 Step -1
        If isEmptyCol(c) Or (removeAll And isConstCol(c)) Then
            ws.Columns(c).Delete
            delCols = delCols + 1
        End If
    Next c
    crtFast False
    crtLog MACRO, ws, delCols & " columns and " & delRows & " rows removed"
    crtMsg "Removed " & delCols & " column(s) and " & delRows & " row(s)." & vbLf & _
           "The table now has " & (lastC - delCols) & " columns.", vbInformation
    Exit Sub
Fail:
    failMsg = Err.Description
    crtFast False
    crtMsg "Stopped: " & failMsg & vbLf & "A backup copy of the sheet is in the separate backup workbook (see its ""CRT Backup Log"" sheet).", vbExclamation
End Sub

Private Function ShouldDeleteRow(ByVal sheetRow As Long, ByVal hdrRow As Long, isEmptyRow() As Boolean, _
                                 ByVal totalsRow As Long, ByVal removeAll As Boolean) As Boolean
    If sheetRow = totalsRow And removeAll Then ShouldDeleteRow = True: Exit Function
    If sheetRow - hdrRow >= 1 And sheetRow - hdrRow <= UBound(isEmptyRow) Then
        ShouldDeleteRow = isEmptyRow(sheetRow - hdrRow)
    End If
End Function

Private Function RowTextCount(arr As Variant, ByVal lastDataRow As Long, ByVal lastC As Long) As Long
    Dim c As Long
    For c = 1 To lastC
        If VarType(arr(lastDataRow, c)) = vbString Then
            If Len(Trim$(arr(lastDataRow, c))) > 0 Then RowTextCount = RowTextCount + 1
        End If
    Next c
End Function

Private Function ShowValue(arr As Variant, ByVal lastData As Long, ByVal c As Long, isEmptyRow() As Boolean) As String
    Dim r As Long
    For r = 1 To lastData
        If Not isEmptyRow(r) Then
            If Not IsBlankValue(arr(r + 1, c)) Then
                If IsError(arr(r + 1, c)) Then ShowValue = "(error)" Else ShowValue = CStr(arr(r + 1, c))
                Exit Function
            End If
        End If
    Next r
End Function


' ============================================================
'  Column profiles (stored as small text files in %APPDATA%\CRT Profiles)
' ============================================================
Public Sub CRT_SaveColumnProfile()
    Dim ws As Worksheet, hdrRow As Long, lastR As Long, lastC As Long, c As Long
    Dim nm As String, body As String, cnt As Long, h As String, path As String

    Set ws = ActiveSheet
    If Not crtTable(ws, hdrRow, lastR, lastC) Then crtMsg "This sheet is empty.", vbExclamation: Exit Sub
    For c = 1 To lastC
        h = crtCleanText(CStr(crtSafe(ws.Cells(hdrRow, c).Value)))
        If Len(h) > 0 Then
            body = body & crtKey(h) & vbTab & h & vbCrLf
            cnt = cnt + 1
        End If
    Next c
    If cnt = 0 Then crtMsg "No column headers found in row " & hdrRow & ".", vbExclamation: Exit Sub

    nm = crtAskText("Save the " & cnt & " columns of this table (in this order) as a profile." & vbLf & vbLf & _
                    "Arrange and delete columns first so the sheet looks the way you want, then save." & vbLf & vbLf & _
                    "Profile name (e.g. Service breakdown):", ws.Name)
    nm = SafeFileName(nm)
    If Len(nm) = 0 Then Exit Sub
    path = ProfileFolder() & Application.PathSeparator & nm & ".txt"
    If Len(Dir$(path)) > 0 Then
        If crtMsg("A profile called """ & nm & """ already exists. Overwrite it?", vbQuestion + vbYesNo) <> vbYes Then Exit Sub
    End If
    If WriteTextFile(path, body) Then
        crtMsg "Profile """ & nm & """ saved with " & cnt & " columns." & vbLf & path, vbInformation
    Else
        crtMsg "Could not save the profile to:" & vbLf & path, vbExclamation
    End If
End Sub

Public Sub CRT_ApplyColumnProfile()
    Const MACRO As String = "Apply Column Profile"
    Dim ws As Worksheet, hdrRow As Long, lastR As Long, lastC As Long, c As Long, i As Long, n As Long
    Dim folder As String, f As String, names As String, list As String, cnt As Long, pick As String
    Dim body As String, lines() As String, parts() As String, keyWanted As String
    Dim found() As Long, used() As Boolean, missing As String, removedCnt As Long, msg As String

    Set ws = ActiveSheet
    If Not crtTable(ws, hdrRow, lastR, lastC) Then crtMsg "This sheet is empty.", vbExclamation: Exit Sub

    folder = ProfileFolder()
    f = Dir$(folder & Application.PathSeparator & "*.txt")
    Do While Len(f) > 0
        cnt = cnt + 1
        names = names & Left$(f, Len(f) - 4) & vbLf
        list = list & cnt & ") " & Left$(f, Len(f) - 4) & vbLf
        f = Dir$()
    Loop
    If cnt = 0 Then crtMsg "No profiles saved yet. Use CRT_SaveColumnProfile first.", vbInformation: Exit Sub

    pick = crtAskText("Which profile? Type its number or name:" & vbLf & vbLf & list, "1")
    If Len(pick) = 0 Then Exit Sub
    If IsAllDigits(pick) Then
        If CLng(pick) < 1 Or CLng(pick) > cnt Then Exit Sub
        pick = Split(names, vbLf)(CLng(pick) - 1)
    End If
    body = ReadTextFile(folder & Application.PathSeparator & SafeFileName(pick) & ".txt")
    If Len(body) = 0 Then crtMsg "Profile """ & pick & """ not found or empty.", vbExclamation: Exit Sub

    lines = Split(Replace(body, vbCr, ""), vbLf)
    ReDim found(1 To UBound(lines) + 1): ReDim used(1 To lastC)
    For i = 0 To UBound(lines)
        If Len(Trim$(lines(i))) > 0 Then
            parts = Split(lines(i), vbTab)
            keyWanted = parts(0)
            For c = 1 To lastC
                If Not used(c) Then
                    If crtKey(ws.Cells(hdrRow, c).Value) = keyWanted Then
                        n = n + 1: found(n) = c: used(c) = True
                        Exit For
                    End If
                End If
            Next c
            If c > lastC Then
                If UBound(parts) >= 1 Then missing = crtAppendLine(missing, parts(1)) _
                                      Else missing = crtAppendLine(missing, parts(0))
            End If
        End If
    Next i
    If n = 0 Then crtMsg "None of the profile's columns were found in row " & hdrRow & ".", vbExclamation: Exit Sub
    removedCnt = lastC - n

    msg = "Profile """ & pick & """:" & vbLf & "- keep " & n & " column(s) in the profile's order" & vbLf & _
          "- remove " & removedCnt & " other column(s)" & vbLf
    If Len(missing) > 0 Then msg = msg & "- not in this sheet:" & crtShortList(missing, 15) & vbLf
    msg = msg & vbLf & "Apply? A backup copy of the sheet is made first."
    If crtMsg(msg, vbQuestion + vbYesNo) <> vbYes Then Exit Sub

    crtBackupSheet ws, MACRO
    crtFast True
    On Error GoTo Fail
    ' copy the kept columns, in profile order, to the right of the table,
    ' then delete the original block so they slide into column A onwards
    For i = 1 To n
        ws.Columns(found(i)).Copy Destination:=ws.Columns(lastC + i)
    Next i
    ws.Range(ws.Columns(1), ws.Columns(lastC)).Delete
    crtFast False
    crtLog MACRO, ws, "Profile " & pick & ": kept " & n & ", removed " & removedCnt
    crtMsg "Done: " & n & " column(s) kept, " & removedCnt & " removed.", vbInformation
    Exit Sub
Fail:
    failMsg = Err.Description
    crtFast False
    crtMsg "Stopped: " & failMsg & vbLf & "A backup copy of the sheet is in the separate backup workbook (see its ""CRT Backup Log"" sheet).", vbExclamation
End Sub

Private Function ProfileFolder() As String
    Dim baseDir As String, p As String, sep As String
    sep = Application.PathSeparator
    baseDir = Environ("APPDATA")
    If Len(baseDir) = 0 Then baseDir = Environ("HOME")
    If Len(baseDir) = 0 Then baseDir = CurDir
    p = baseDir & sep & "CRT Profiles"
    On Error Resume Next
    If Len(Dir$(p, vbDirectory)) = 0 Then MkDir p
    ProfileFolder = p
End Function

Private Function SafeFileName(ByVal s As String) As String
    Dim ch As Variant
    s = crtCleanText(s)
    For Each ch In Array("\", "/", ":", "*", "?", """", "<", ">", "|")
        s = Replace(s, ch, "_")
    Next ch
    SafeFileName = Left$(s, 80)
End Function

Private Function WriteTextFile(ByVal path As String, ByVal text As String) As Boolean
    Dim st As Object, f As Integer
    On Error GoTo PlainFile
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.WriteText text
    st.SaveToFile path, 2
    st.Close
    WriteTextFile = True
    Exit Function
PlainFile:
    On Error GoTo Failed
    f = FreeFile
    Open path For Output As #f
    Print #f, text;
    Close #f
    WriteTextFile = True
    Exit Function
Failed:
End Function

Private Function ReadTextFile(ByVal path As String) As String
    Dim st As Object, f As Integer, s As String, ln As String
    If Len(Dir$(path)) = 0 Then Exit Function
    On Error GoTo PlainFile
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.LoadFromFile path
    ReadTextFile = st.ReadText
    st.Close
    Exit Function
PlainFile:
    On Error GoTo Failed
    f = FreeFile
    Open path For Input As #f
    Do While Not EOF(f)
        Line Input #f, ln
        s = s & ln & vbLf
    Loop
    Close #f
    ReadTextFile = s
    Exit Function
Failed:
End Function


' ============================================================
'  Unmerge & fill / fill down
' ============================================================
Public Sub CRT_UnmergeAndFill()
    Const MACRO As String = "Unmerge & Fill"
    Dim ws As Worksheet, rng As Range, cell As Range, ma As Range, v As Variant
    Dim areas As Collection, a As Variant, cnt As Long, ans As Long, fillAll As Boolean

    Set ws = ActiveSheet
    If TypeName(Selection) = "Range" And Selection.Cells.Count > 1 Then
        Set rng = Selection
    Else
        Set rng = ws.UsedRange
    End If

    Set areas = New Collection
    crtStatus "Looking for merged cells..."
    For Each cell In rng.Cells
        If cell.MergeCells Then
            Set ma = cell.MergeArea
            If ma.Cells(1, 1).Address = cell.Address Then areas.Add ma.Address
        End If
    Next cell
    crtStatus ""
    If areas.Count = 0 Then crtMsg "No merged cells in " & rng.Address(False, False) & ".", vbInformation: Exit Sub

    ans = crtMsg(areas.Count & " merged area(s) found." & vbLf & vbLf & _
                 "YES = unmerge and repeat the value in every cell (best for filtering and sorting)" & vbLf & _
                 "NO = unmerge and keep the value only in the first cell" & vbLf & _
                 "CANCEL = change nothing", vbQuestion + vbYesNoCancel)
    If ans = vbCancel Then Exit Sub
    fillAll = (ans = vbYes)

    crtBackupSheet ws, MACRO
    crtFast True
    On Error GoTo Fail
    For Each a In areas
        Set ma = ws.Range(a)
        v = ma.Cells(1, 1).Value
        ma.UnMerge
        If fillAll And Not IsEmpty(v) Then ma.Value = v
        cnt = cnt + 1
    Next a
    crtFast False
    crtLog MACRO, ws, cnt & " merged areas"
    crtMsg cnt & " merged area(s) unmerged.", vbInformation
    Exit Sub
Fail:
    failMsg = Err.Description
    crtFast False
    crtMsg "Stopped: " & failMsg, vbExclamation
End Sub

Public Sub CRT_FillDownBlanks()
    Const MACRO As String = "Fill Down Blanks"
    Dim ws As Worksheet, hdrRow As Long, lastR As Long, lastC As Long
    Dim sel As Range, area As Range, colCell As Range, c As Long, r As Long, rTop As Long, rBot As Long
    Dim vals As Variant, frm As Variant, lastV As Variant, haveLast As Boolean, cnt As Long, total As Long
    Dim cols As Collection, colList As String, item As Variant

    Set ws = ActiveSheet
    If Not crtTable(ws, hdrRow, lastR, lastC) Then crtMsg "This sheet is empty.", vbExclamation: Exit Sub
    Set sel = crtAskRange("Select the column(s) to fill down (a cell in each is enough; hold Ctrl for several)." & vbLf & _
                          "Empty cells get the value of the cell above them, from row " & hdrRow + 1 & " to " & lastR & ".", _
                          ActiveCell.Address)
    If sel Is Nothing Then Exit Sub
    If sel.Worksheet.Name <> ws.Name Then crtMsg "Please select columns on the active sheet.", vbExclamation: Exit Sub

    Set cols = New Collection
    On Error Resume Next
    For Each area In sel.Areas
        For Each colCell In area.Rows(1).Cells
            cols.Add colCell.Column, "c" & colCell.Column
        Next colCell
    Next area
    On Error GoTo 0

    rTop = hdrRow + 1: rBot = lastR
    ' count first
    For Each item In cols
        vals = crtValues(ws.Range(ws.Cells(rTop, item), ws.Cells(rBot, item)))
        haveLast = False
        For r = 1 To UBound(vals, 1)
            If IsBlankValue(vals(r, 1)) Then
                If haveLast Then total = total + 1
            Else
                haveLast = True
            End If
        Next r
        colList = crtAppendLine(colList, crtCleanText(CStr(crtSafe(ws.Cells(hdrRow, item).Value))))
    Next item
    If total = 0 Then crtMsg "No empty cells to fill in the selected column(s).", vbInformation: Exit Sub
    If crtMsg("Fill " & total & " empty cell(s) from the cell above in:" & crtShortList(colList) & vbLf & vbLf & _
              "A backup copy of the sheet is made first.", vbQuestion + vbYesNo) <> vbYes Then Exit Sub

    crtBackupSheet ws, MACRO
    crtFast True
    For Each item In cols
        c = item
        vals = crtValues(ws.Range(ws.Cells(rTop, c), ws.Cells(rBot, c)))
        frm = crtFormulas(ws.Range(ws.Cells(rTop, c), ws.Cells(rBot, c)))
        haveLast = False
        For r = 1 To UBound(vals, 1)
            If IsBlankValue(vals(r, 1)) And Not IsFormulaText(frm(r, 1)) Then
                If haveLast Then
                    If VarType(lastV) = vbString Then
                        ws.Cells(rTop + r - 1, c).Value = crtAsText(lastV)
                    Else
                        ws.Cells(rTop + r - 1, c).Value = lastV
                    End If
                    ws.Cells(rTop + r - 1, c).NumberFormat = ws.Cells(rTop + r - 2, c).NumberFormat
                    cnt = cnt + 1
                End If
            Else
                lastV = vals(r, 1): haveLast = True
            End If
        Next r
    Next item
    crtFast False
    crtLog MACRO, ws, cnt & " cells filled"
    crtMsg cnt & " cell(s) filled.", vbInformation
End Sub


' ============================================================
'  Move rows by colour
' ============================================================
Public Sub CRT_MoveRowsByColour()
    Const MACRO As String = "Move Rows by Colour"
    Dim ws As Worksheet, dest As Worksheet, pick As Range, hdrRow As Long, lastR As Long, lastC As Long
    Dim clr As Long, col As Long, r As Long, k As Long, nr As Long, cnt As Long
    Dim rowsToMove() As Long, i As Long, startR As Long, blockEnd As Long, wb As Workbook

    Set pick = crtAskRange("Click a cell that has the fill colour of the rows to move" & vbLf & _
                           "(for example a red 'cancelled' line). Rows are matched on that column.", ActiveCell.Address)
    If pick Is Nothing Then Exit Sub
    Set pick = pick.Cells(1, 1)
    Set ws = crtSheetOf(pick)
    Set wb = crtBookOf(ws)
    If pick.Interior.ColorIndex = xlNone Then crtMsg "That cell has no fill colour.", vbExclamation: Exit Sub
    clr = pick.Interior.Color: col = pick.Column
    If Not crtTable(ws, hdrRow, lastR, lastC) Then Exit Sub

    ReDim rowsToMove(1 To lastR)
    For r = hdrRow + 1 To lastR
        If ws.Cells(r, col).Interior.ColorIndex <> xlNone Then
            If ws.Cells(r, col).Interior.Color = clr Then k = k + 1: rowsToMove(k) = r
        End If
    Next r
    If k = 0 Then crtMsg "No rows with that colour in column " & crtColLetter(col) & ".", vbInformation: Exit Sub
    If crtMsg(k & " row(s) have that colour in column " & crtColLetter(col) & "." & vbLf & vbLf & _
              "Move them to the sheet """ & REMOVED_SHEET & """ (with the sheet and row they came from)?" & vbLf & _
              "A backup copy of the sheet is made first.", vbQuestion + vbYesNo) <> vbYes Then Exit Sub

    crtBackupSheet ws, MACRO
    crtFast True
    On Error GoTo Fail
    If crtSheetExists(wb, REMOVED_SHEET) Then
        Set dest = wb.Worksheets(REMOVED_SHEET)
        nr = crtLastRow(dest) + 1
    Else
        Set dest = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
        dest.Name = REMOVED_SHEET
        ws.Range(ws.Cells(hdrRow, 1), ws.Cells(hdrRow, lastC)).Copy Destination:=dest.Cells(1, 1)
        dest.Cells(1, lastC + 1).Value = "Moved from"
        dest.Cells(1, lastC + 2).Value = "Moved on"
        dest.Rows(1).Font.Bold = True
        nr = 2
    End If
    For i = 1 To k
        ws.Range(ws.Cells(rowsToMove(i), 1), ws.Cells(rowsToMove(i), lastC)).Copy Destination:=dest.Cells(nr, 1)
        dest.Cells(nr, lastC + 1).Value = ws.Name & " row " & rowsToMove(i)
        dest.Cells(nr, lastC + 2).Value = Now
        dest.Cells(nr, lastC + 2).NumberFormat = "dd.mm.yyyy hh:mm"
        nr = nr + 1
    Next i
    ' delete bottom-up in blocks of consecutive rows
    i = k
    Do While i >= 1
        blockEnd = rowsToMove(i): startR = blockEnd
        Do While i > 1
            If rowsToMove(i - 1) <> startR - 1 Then Exit Do
            i = i - 1: startR = rowsToMove(i)
        Loop
        ws.Rows(startR & ":" & blockEnd).Delete
        i = i - 1
    Loop
    ws.Activate
    crtFast False
    crtLog MACRO, ws, k & " rows moved to " & REMOVED_SHEET
    crtMsg k & " row(s) moved to """ & REMOVED_SHEET & """.", vbInformation
    Exit Sub
Fail:
    failMsg = Err.Description
    crtFast False
    crtMsg "Stopped: " & failMsg & vbLf & "A backup copy of the sheet is in the separate backup workbook (see its ""CRT Backup Log"" sheet).", vbExclamation
End Sub



' ============================================================
'  Duplicates
' ============================================================
Public Sub CRT_HighlightDuplicates()
    Const MACRO As String = "Highlight Duplicates"
    Dim ws As Worksheet, hdrRow As Long, lastR As Long, lastC As Long, pick As Range, area As Range, cell As Range
    Dim keyCols() As Long, nKey As Long, c As Long, r As Long, i As Long, defAddr As String
    Dim arr As Variant, keys() As String, map As Collection, idx As Long, nGroups As Long
    Dim counts() As Long, groupNo() As Long, seen() As Long, outCol As Long, nRows As Long
    Dim dupRows As Long, dupGroups As Long, colNames As String, parts As String, v As Variant
    Dim pc As Long, pd As Long, ps As Long, groupLabel() As Long, nextLabel As Long

    Set ws = ActiveSheet
    If Not crtTable(ws, hdrRow, lastR, lastC) Then crtMsg "This sheet is empty.", vbExclamation: Exit Sub
    If lastR <= hdrRow + 1 Then crtMsg "Not enough rows to compare.", vbInformation: Exit Sub

    ' default: patient + date + service when those columns exist
    pc = crtFindCol(ws, hdrRow, lastC, "HASTA NO|PATIENT NO|PATIENT ID|SUBJECT|DENEK")
    pd = crtFindCol(ws, hdrRow, lastC, "ISLEM TARIHI|TARIH|DATE|VISIT DATE")
    ps = crtFindCol(ws, hdrRow, lastC, "ISLEM ADI|HIZMET ADI|HIZMET|SERVICE|PROCEDURE")
    If pc > 0 And pd > 0 And ps > 0 Then
        defAddr = ws.Cells(hdrRow, pc).Address & "," & ws.Cells(hdrRow, pd).Address & "," & ws.Cells(hdrRow, ps).Address
    Else
        defAddr = ActiveCell.Address
    End If
    Set pick = crtAskRange("Select the HEADER cells of the columns that together identify one line" & vbLf & _
                           "(hold Ctrl to pick several). Suggested: patient, date, service.", defAddr)
    If pick Is Nothing Then Exit Sub

    ReDim keyCols(1 To lastC)
    For Each area In pick.Areas
        For Each cell In area.Rows(1).Cells
            If cell.Column <= lastC Then
                For i = 1 To nKey
                    If keyCols(i) = cell.Column Then Exit For
                Next i
                If i > nKey Then
                    nKey = nKey + 1: keyCols(nKey) = cell.Column
                    colNames = crtAppendLine(colNames, crtCleanText(CStr(crtSafe(ws.Cells(hdrRow, cell.Column).Value))))
                End If
            End If
        Next cell
    Next area
    If nKey = 0 Then Exit Sub

    ' existing "Duplicate check" column is reused
    outCol = crtFindColExact(ws, hdrRow, lastC, DUP_COL_HEADER)
    arr = crtValues(ws.Range(ws.Cells(hdrRow + 1, 1), ws.Cells(lastR, lastC)))
    nRows = UBound(arr, 1)
    ReDim keys(1 To nRows): ReDim groupNo(1 To nRows): ReDim counts(1 To nRows): ReDim seen(1 To nRows)
    Set map = New Collection
    For r = 1 To nRows
        parts = ""
        For i = 1 To nKey
            v = arr(r, keyCols(i))
            If IsError(v) Then
                parts = parts & "|#ERR"
            ElseIf VarType(v) = vbDate Then
                parts = parts & "|" & CStr(CLng(Int(v)))     ' same day, any time
            ElseIf IsBlankValue(v) Then
                parts = parts & "|"
            Else
                parts = parts & "|" & crtKey(v)
            End If
        Next i
        If Len(Replace(parts, "|", "")) > 0 Then
            keys(r) = parts
            idx = crtIdx(map, parts)
            If idx = 0 Then nGroups = nGroups + 1: idx = nGroups: crtIdxAdd map, parts, idx
            groupNo(r) = idx
            counts(idx) = counts(idx) + 1
        End If
    Next r

    For r = 1 To nRows
        If groupNo(r) > 0 Then
            If counts(groupNo(r)) > 1 Then dupRows = dupRows + 1
        End If
    Next r
    If dupRows = 0 Then crtMsg "No repeated lines on:" & crtShortList(colNames), vbInformation: Exit Sub

    crtFast True
    If outCol = 0 Then
        outCol = lastC + 1
        ws.Cells(hdrRow, outCol).Value = DUP_COL_HEADER
        ws.Cells(hdrRow, outCol).Font.Bold = True
    Else
        ws.Range(ws.Cells(hdrRow + 1, outCol), ws.Cells(lastR, outCol)).ClearContents
    End If
    ReDim seen(1 To nGroups)
    ReDim groupLabel(1 To nGroups)
    For r = 1 To nRows
        idx = groupNo(r)
        If idx > 0 Then
            If counts(idx) > 1 Then
                If groupLabel(idx) = 0 Then nextLabel = nextLabel + 1: groupLabel(idx) = nextLabel
                seen(idx) = seen(idx) + 1
                ws.Cells(hdrRow + r, outCol).Value = "Group " & groupLabel(idx) & ": " & seen(idx) & " of " & counts(idx)
                For i = 1 To nKey
                    ws.Cells(hdrRow + r, keyCols(i)).Interior.Color = CRT_CLR_DUP
                Next i
                ws.Cells(hdrRow + r, outCol).Interior.Color = CRT_CLR_DUP
            End If
        End If
    Next r
    dupGroups = nextLabel
    crtFast False
    crtLog MACRO, ws, dupRows & " rows in " & dupGroups & " groups"
    crtMsg dupRows & " line(s) in " & dupGroups & " group(s) repeat on:" & crtShortList(colNames) & vbLf & vbLf & _
           "They are marked orange, and column """ & DUP_COL_HEADER & """ shows the group." & vbLf & _
           "Filter that column to review them. CRT_ClearHighlights removes the marks.", vbInformation
End Sub

Public Sub CRT_ClearHighlights()
    Dim ws As Worksheet, hdrRow As Long, lastR As Long, lastC As Long, outCol As Long, r As Long, c As Long, cnt As Long
    Set ws = ActiveSheet
    If Not crtTable(ws, hdrRow, lastR, lastC) Then Exit Sub
    outCol = crtFindColExact(ws, hdrRow, lastC, DUP_COL_HEADER)
    If outCol = 0 Then crtMsg "No """ & DUP_COL_HEADER & """ column on this sheet.", vbInformation: Exit Sub
    crtFast True
    For r = hdrRow + 1 To lastR
        If Not IsBlankValue(ws.Cells(r, outCol).Value) Then
            For c = 1 To lastC
                If ws.Cells(r, c).Interior.ColorIndex <> xlNone Then
                    If ws.Cells(r, c).Interior.Color = CRT_CLR_DUP Then ws.Cells(r, c).Interior.ColorIndex = xlNone
                End If
            Next c
            cnt = cnt + 1
        End If
    Next r
    ws.Columns(outCol).Delete
    crtFast False
    crtMsg "Duplicate marks removed from " & cnt & " row(s).", vbInformation
End Sub


' ============================================================
'  Shared private helpers
' ============================================================
' Selection (if more than one cell) clipped to the table, else the whole table
Private Sub crtWorkArea(ByVal ws As Worksheet, ByVal hdrRow As Long, ByVal lastR As Long, ByVal lastC As Long, _
                        ByRef r1 As Long, ByRef r2 As Long, ByRef c1 As Long, ByRef c2 As Long)
    Dim sel As Range
    r1 = hdrRow: r2 = lastR: c1 = 1: c2 = lastC
    On Error Resume Next
    If TypeName(Selection) = "Range" Then Set sel = Selection.Areas(1)
    On Error GoTo 0
    If sel Is Nothing Then Exit Sub
    If sel.Worksheet.Name <> ws.Name Or sel.Cells.Count <= 1 Then Exit Sub
    r1 = sel.Row: r2 = sel.Row + sel.Rows.Count - 1
    c1 = sel.Column: c2 = sel.Column + sel.Columns.Count - 1
    If r2 > lastR Then r2 = lastR
    If c2 > lastC Then c2 = lastC
    If r1 > r2 Or c1 > c2 Then r1 = hdrRow: r2 = lastR: c1 = 1: c2 = lastC
End Sub


Private Function crtFormulas(ByVal rng As Range) As Variant
    Dim f As Variant, one As Variant
    f = rng.Formula
    If Not IsArray(f) Then
        one = f
        ReDim f(1 To 1, 1 To 1)
        f(1, 1) = one
    End If
    crtFormulas = f
End Function

Private Function IsFormulaText(ByVal f As Variant) As Boolean
    If VarType(f) = vbString Then IsFormulaText = (Left$(f, 1) = "=")
End Function


Private Function ValueKey(ByVal v As Variant) As String
    If IsError(v) Then
        ValueKey = "#ERR"
    ElseIf VarType(v) = vbString Then
        ValueKey = "s" & crtKey(v)
    ElseIf VarType(v) = vbDate Then
        ValueKey = "d" & CStr(CDbl(v))
    Else
        ValueKey = "n" & CStr(v)
    End If
End Function

Private Function SameValue(ByVal a As Variant, ByVal b As Variant) As Boolean
    On Error Resume Next
    If IsError(a) Or IsError(b) Then Exit Function
    If IsEmpty(a) And IsEmpty(b) Then SameValue = True: Exit Function
    If VarType(a) <> VarType(b) Then Exit Function
    SameValue = (a = b)
End Function

