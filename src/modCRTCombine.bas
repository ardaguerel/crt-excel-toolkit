Attribute VB_Name = "modCRTCombine"
Option Explicit

' ============================================================
'  Clinical Research Tools - joining sheets and files
'  Needs modCRTCore.
'
'  CRT_ImportSheetsFromFiles
'     Run it in the workbook you want to fill (for example a new,
'     empty one). Pick one or more files; every sheet in them is
'     copied into this workbook as its own sheet, with formatting.
'
'  CRT_CombineFolder
'     Pick a folder; every Excel/CSV file in it is copied into a
'     new workbook, and if you want, stacked into one sheet.
'
'  CRT_AppendSheetsToOne
'     Stacks all sheets of this workbook into one "Combined" sheet
'     with a single header row and no gaps. Columns are matched by
'     header name (Turkish letters and spacing do not matter), so a
'     different column order or an extra column does not shift data.
' ============================================================

' ---- Settings ----------------------------------------------
Private Const INCLUDE_HIDDEN As Boolean = False   ' also use hidden (not very hidden) sheets
Private Const PREFIX_FILE_NAME As Boolean = True  ' Import: name sheets "File - Sheet"
Private Const HEADER_ROW As Long = 1              ' Append: row that holds the headers
Private Const ADD_SOURCE_COL As Boolean = True    ' Append: add a "Source sheet" column
Private Const SKIP_BLANK_ROWS As Boolean = True   ' Append: drop rows that are completely empty
Private Const COMBINED_NAME As String = "Combined"
' ------------------------------------------------------------

Private failMsg As String


' ============================================================
'  Copy every sheet of the selected files into this workbook
' ============================================================
Public Sub CRT_ImportSheetsFromFiles()
    Dim target As Workbook, files As Variant
    Set target = ActiveWorkbook
    If target Is Nothing Then
        crtMsg "Open the workbook you want to copy the sheets into, then run the macro again.", vbExclamation
        Exit Sub
    End If
    If crtTestMode Then
        files = Split(crtAskText("Files (separated by |)", ""), "|")
    Else
        files = Application.GetOpenFilename( _
            FileFilter:="Excel files (*.xlsx;*.xlsm;*.xlsb;*.xls;*.csv),*.xlsx;*.xlsm;*.xlsb;*.xls;*.csv", _
            Title:="Select the files whose sheets you want to copy", MultiSelect:=True)
    End If
    If Not IsArray(files) Then Exit Sub                     ' cancelled
    If UBound(files) < LBound(files) Then Exit Sub
    crtMsg ImportFiles(target, files, True), vbInformation
End Sub


' ============================================================
'  Copy every file of a folder into a new workbook
' ============================================================
Public Sub CRT_CombineFolder()
    Dim folder As String, f As String, list As String, files As Variant, n As Long
    Dim target As Workbook, msg As String, sep As String

    If crtTestMode Then
        folder = crtAskText("Folder", "")
    Else
        With Application.FileDialog(4)                     ' msoFileDialogFolderPicker
            .Title = "Pick the folder whose Excel/CSV files you want to combine"
            .AllowMultiSelect = False
            If .Show <> -1 Then Exit Sub
            folder = .SelectedItems(1)
        End With
    End If
    If Len(folder) = 0 Then Exit Sub
    sep = Application.PathSeparator
    If Right$(folder, 1) = sep Then folder = Left$(folder, Len(folder) - 1)

    f = Dir$(folder & sep & "*.*")
    Do While Len(f) > 0
        Select Case LCase$(Mid$(f, InStrRev(f, ".") + 1))
            Case "xlsx", "xlsm", "xlsb", "xls", "csv"
                If Left$(f, 2) <> "~$" Then                ' Excel lock files
                    list = crtAppendLine(list, folder & sep & f)
                    n = n + 1
                End If
        End Select
        f = Dir$()
    Loop
    If n = 0 Then crtMsg "No Excel or CSV files in" & vbLf & folder, vbExclamation: Exit Sub
    If crtMsg(n & " file(s) found in" & vbLf & folder & vbLf & vbLf & _
              "Copy all their sheets into a new workbook?", vbQuestion + vbYesNo) <> vbYes Then Exit Sub

    files = Split(list, vbLf)
    Set target = Workbooks.Add
    msg = ImportFiles(target, files, True)
    target.Activate
    If crtMsg(msg & vbLf & vbLf & "Also stack all sheets into one """ & COMBINED_NAME & """ sheet?", _
              vbQuestion + vbYesNo) = vbYes Then CRT_AppendSheetsToOne
End Sub


' Copies the sheets of each file into target. Returns the summary text.
Private Function ImportFiles(ByVal target As Workbook, ByVal files As Variant, ByVal dropStarter As Boolean) As String
    Dim src As Workbook, wbOpen As Workbook, ws As Worksheet, starter As Worksheet, i As Long
    Dim wasOpen As Boolean, copied As Long, skipped As Long, failed As String, baseName As String
    Dim wantName As String, msg As String, links As Variant, nm As String

    ' a new workbook starts with an empty sheet: remove it once something is copied
    If dropStarter And target.Worksheets.Count = 1 Then
        If crtLastRow(target.Worksheets(1)) = 0 Then Set starter = target.Worksheets(1)
    End If

    crtFast True
    Application.DisplayAlerts = False
    On Error GoTo Fail
    For i = LBound(files) To UBound(files)
        If Len(CStr(files(i))) > 0 And StrComp(CStr(files(i)), target.FullName, vbTextCompare) <> 0 Then
            crtStatus "Copying " & CStr(files(i)) & "..."
            Set src = Nothing: wasOpen = False
            For Each wbOpen In Workbooks
                If StrComp(wbOpen.FullName, CStr(files(i)), vbTextCompare) = 0 Then
                    Set src = wbOpen: wasOpen = True: Exit For
                End If
            Next wbOpen
            If src Is Nothing Then
                On Error Resume Next
                Set src = Workbooks.Open(Filename:=CStr(files(i)), UpdateLinks:=0, ReadOnly:=True, Local:=True)
                On Error GoTo Fail
            End If
            If src Is Nothing Then
                failed = crtAppendLine(failed, CStr(files(i)))
            Else
                baseName = Left$(FileBaseName(src.Name), 15)
                For Each ws In src.Worksheets
                    If ws.Visible = xlSheetVisible Or (INCLUDE_HIDDEN And ws.Visible = xlSheetHidden) Then
                        nm = ""
                        On Error Resume Next
                        ws.Copy After:=target.Sheets(target.Sheets.Count)
                        nm = Err.Description
                        Err.Clear
                        On Error GoTo Fail
                        If Len(nm) > 0 Then
                            failed = crtAppendLine(failed, src.Name & " / " & ws.Name & " (" & nm & ")")
                        Else
                            With target.Sheets(target.Sheets.Count)
                                .Visible = xlSheetVisible
                                If PREFIX_FILE_NAME Then wantName = baseName & " - " & ws.Name Else wantName = ws.Name
                                If StrComp(.Name, crtValidSheetName(wantName), vbTextCompare) <> 0 Then
                                    .Name = crtUniqueSheetName(target, wantName)
                                End If
                            End With
                            copied = copied + 1
                        End If
                    Else
                        skipped = skipped + 1
                    End If
                Next ws
                If Not wasOpen Then src.Close SaveChanges:=False
                Set src = Nothing
            End If
        End If
    Next i
    If copied > 0 And Not starter Is Nothing Then starter.Delete
    If copied > 0 Then target.Sheets(1).Activate

Done:
    Application.DisplayAlerts = True
    crtFast False
    msg = copied & " sheet(s) copied into " & target.Name & "."
    If skipped > 0 Then msg = msg & vbLf & skipped & " hidden sheet(s) skipped."
    links = Empty
    On Error Resume Next
    links = target.LinkSources(xlExcelLinks)
    On Error GoTo 0
    If IsArray(links) Then
        msg = msg & vbLf & vbLf & "Some formulas now point to the source files. " & _
              "To keep values only: Data > Edit Links > Break Link."
    End If
    If Len(failed) > 0 Then msg = msg & vbLf & vbLf & "Not copied:" & crtShortList(failed)
    ImportFiles = msg
    Exit Function

Fail:
    failed = crtAppendLine(failed, "Stopped early: " & Err.Description)
    On Error Resume Next
    If Not src Is Nothing Then
        If Not wasOpen Then src.Close SaveChanges:=False
    End If
    Resume Done
End Function


' ============================================================
'  Stack all sheets of this workbook into one "Combined" sheet
' ============================================================
Public Sub CRT_AppendSheetsToOne()
    Const MACRO As String = "Append Sheets"
    Dim wb As Workbook, ws As Worksheet, outWs As Worksheet, sheetsToUse As Collection
    Dim colMap As Collection, colName() As String, colFmt() As String, hdr() As String, hdrKey() As String
    Dim idx() As Long, data As Variant, v As Variant, outArr() As Variant
    Dim nCols As Long, outCols As Long, totalRows As Long, outR As Long
    Dim lastR As Long, lastC As Long, r As Long, c As Long, k As Long
    Dim rowEmpty As Boolean, newCols As String, msg As String, fmt As String

    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    Set colMap = New Collection
    Set sheetsToUse = New Collection

    ' ---- pass 1: which sheets, which columns, how many rows ----
    For Each ws In wb.Worksheets
        If StrComp(ws.Name, COMBINED_NAME, vbTextCompare) <> 0 _
           And (ws.Visible = xlSheetVisible Or (INCLUDE_HIDDEN And ws.Visible = xlSheetHidden)) Then
            lastR = crtLastRow(ws): lastC = crtLastCol(ws)
            If lastR > HEADER_ROW And lastC > 0 Then
                sheetsToUse.Add ws
                totalRows = totalRows + (lastR - HEADER_ROW)
                HeaderKeys ws, lastC, hdr, hdrKey
                For c = 1 To lastC
                    If crtIdx(colMap, hdrKey(c)) = 0 Then
                        nCols = nCols + 1
                        crtIdxAdd colMap, hdrKey(c), nCols
                        ReDim Preserve colName(1 To nCols)
                        ReDim Preserve colFmt(1 To nCols)
                        colName(nCols) = hdr(c)
                        colFmt(nCols) = CStr(ws.Cells(HEADER_ROW + 1, c).NumberFormat)
                        If sheetsToUse.Count > 1 Then newCols = crtAppendLine(newCols, hdr(c) & "  (first seen on " & ws.Name & ")")
                    End If
                Next c
            End If
        End If
    Next ws

    If sheetsToUse.Count = 0 Then
        crtMsg "No sheet with a header in row " & HEADER_ROW & " and data below it was found.", vbExclamation
        Exit Sub
    End If
    If totalRows + 1 > wb.Worksheets(1).Rows.Count Then
        crtMsg "The sheets hold " & totalRows & " rows, more than one sheet can take.", vbExclamation
        Exit Sub
    End If
    If crtSheetExists(wb, COMBINED_NAME) Then
        If crtMsg("A sheet named """ & COMBINED_NAME & """ already exists. Replace it?", vbQuestion + vbYesNo) <> vbYes Then Exit Sub
        Application.DisplayAlerts = False
        wb.Sheets(COMBINED_NAME).Delete
        Application.DisplayAlerts = True
    End If

    outCols = nCols
    If ADD_SOURCE_COL Then outCols = nCols + 1
    ReDim outArr(1 To totalRows + 1, 1 To outCols)
    For c = 1 To nCols: outArr(1, c) = colName(c): Next c
    If ADD_SOURCE_COL Then outArr(1, outCols) = "Source sheet"
    outR = 1

    crtFast True
    On Error GoTo Fail
    ' ---- pass 2: copy the values under one header ----
    For Each ws In sheetsToUse
        crtStatus "Appending " & ws.Name & "..."
        lastR = crtLastRow(ws): lastC = crtLastCol(ws)
        HeaderKeys ws, lastC, hdr, hdrKey
        ReDim idx(1 To lastC)
        For c = 1 To lastC
            idx(c) = crtIdx(colMap, hdrKey(c))
        Next c
        data = crtValues(ws.Range(ws.Cells(HEADER_ROW + 1, 1), ws.Cells(lastR, lastC)))
        For r = 1 To UBound(data, 1)
            rowEmpty = False
            If SKIP_BLANK_ROWS Then
                rowEmpty = True
                For c = 1 To lastC
                    v = data(r, c)
                    If IsError(v) Then
                        rowEmpty = False: Exit For
                    ElseIf Not IsEmpty(v) Then
                        If Len(Trim$(CStr(v))) > 0 Then rowEmpty = False: Exit For
                    End If
                Next c
            End If
            If Not rowEmpty Then
                outR = outR + 1
                For c = 1 To lastC
                    v = data(r, c)
                    If VarType(v) = vbString Then v = crtAsText(CStr(v))   ' "00123" stays text
                    outArr(outR, idx(c)) = v
                Next c
                If ADD_SOURCE_COL Then outArr(outR, outCols) = crtAsText(ws.Name)
            End If
        Next r
    Next ws

    Set outWs = wb.Worksheets.Add(Before:=wb.Sheets(1))
    outWs.Name = COMBINED_NAME
    outWs.Range("A1").Resize(outR, outCols).Value = outArr
    If outR > 1 Then
        For c = 1 To nCols
            fmt = colFmt(c)
            If fmt <> "General" And fmt <> "Standard" And Len(fmt) > 0 Then
                outWs.Range(outWs.Cells(2, c), outWs.Cells(outR, c)).NumberFormat = fmt
            End If
        Next c
    End If
    crtFormatOutput outWs, outR, outCols
    crtFast False
    crtLog MACRO, outWs, (outR - 1) & " rows from " & sheetsToUse.Count & " sheets"

    msg = (outR - 1) & " row(s) from " & sheetsToUse.Count & " sheet(s) appended into """ & COMBINED_NAME & """ (values only)."
    If Len(newCols) > 0 Then msg = msg & vbLf & vbLf & "Columns not on the first sheet, added at the end:" & crtShortList(newCols)
    crtMsg msg, vbInformation
    Exit Sub
Fail:
    failMsg = Err.Description
    crtFast False
    crtMsg "Stopped: " & failMsg, vbExclamation
End Sub


' Header texts and matching keys of one sheet; blank headers become
' "Column n", a repeated header on the same sheet becomes "Name (2)"
Private Sub HeaderKeys(ByVal ws As Worksheet, ByVal lastC As Long, hdr() As String, hdrKey() As String)
    Dim c As Long, n As Long, seen As Collection, s As String, baseTxt As String
    ReDim hdr(1 To lastC): ReDim hdrKey(1 To lastC)
    Set seen = New Collection
    For c = 1 To lastC
        baseTxt = crtCleanText(CStr(crtSafe(ws.Cells(HEADER_ROW, c).Value)))
        If Len(baseTxt) = 0 Then baseTxt = "Column " & c
        s = baseTxt: n = 1
        Do While crtIdx(seen, crtKey(s)) > 0
            n = n + 1
            s = baseTxt & " (" & n & ")"
        Loop
        crtIdxAdd seen, crtKey(s), c
        hdr(c) = s: hdrKey(c) = crtKey(s)
    Next c
End Sub

Private Function FileBaseName(ByVal fileName As String) As String
    Dim p As Long
    p = InStrRev(fileName, ".")
    If p > 1 Then FileBaseName = Left$(fileName, p - 1) Else FileBaseName = fileName
End Function
