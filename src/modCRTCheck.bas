Attribute VB_Name = "modCRTCheck"
Option Explicit

' ============================================================
'  Clinical Research Tools - checking and summarising
'  Needs modCRTCore.
'
'  CRT_ContractCheck   service breakdown (active sheet) against a tariff or
'                      contract price list: match by service name, then by
'                      SUT code; price differences, items not in the tariff,
'                      repeated lines. Results on new sheets, data unchanged.
'  CRT_QuickSummary    lines / sum / average / min / max per group (1 or 2 levels)
'  CRT_CompareSheets   two versions of a table, matched on a key column:
'                      rows only in one of them and changed values
'  CRT_CurrencyColumn  new column = amount x rate, amount / rate, or the
'                      rate of each row's date from a rates table
'  CRT_SplitByColumn   one sheet (or one file) per value of a column
' ============================================================

Private Const TOLERANCE_PCT As Double = 0.005     ' 0.5 % price tolerance

' ---- Column names that CRT_ContractCheck looks for ------------
' First match wins; separate names with |. Matching ignores case,
' spacing, punctuation and Turkish letters. Add the header names your
' own hospital system uses; you can also click the columns yourself.
Private Const COL_SERVICE As String = "Islem Adi|IslemAdi|Hizmet Adi|Services Name|Service Name|Hizmet|Service|Procedure|Kalem"
Private Const COL_SUT As String = "SUT Kodu|SUT Code|SUT"
Private Const COL_QTY As String = "Miktar|Adet|Qty|Quantity"
Private Const COL_AMOUNT As String = "Toplam Fatura|Toplam Gelir|Fatura Tutari|Kurum Tutari|Insurance Amount|Tutar|Amount"
Private Const COL_DATE As String = "Islem Tarihi|Tarih|Date"
Private Const COL_PATIENT As String = "Hasta No|Protokol No|Patient Id|Patient No|Protocol No"
Private Const COL_CODE As String = "IslemKodu|Islem Kodu|Kod|Code"
Private Const COL_PRICE As String = "Kurum Fiyati|Birim Fiyat|Unit Price|Fiyat|Price|USD|EUR|Tutar|Amount"
Private failMsg As String


' ============================================================
'  CRT_ContractCheck
' ============================================================
Public Sub CRT_ContractCheck()
    Const MACRO As String = "Contract Check"
    Dim bws As Worksheet, tws As Worksheet, pick As Range, wb As Workbook
    Dim bh As Long, bLastR As Long, bLastC As Long, th As Long, tLastR As Long, tLastC As Long
    Dim bName As Long, bSut As Long, bQty As Long, bAmt As Long, bDate As Long, bPat As Long
    Dim tName As Long, tCode As Long, tSut As Long, tPrice As Long
    Dim msg As String, rateTxt As String, rate As Double, curLbl As String
    Dim bv As Variant, tv As Variant, nameMap As Collection, sutMap As Collection
    Dim r As Long, i As Long, k As String, t As Long, n As Long, d As Double
    Dim tPriceVal() As Double, tPriceOk() As Boolean, tDupNames As Long
    Dim o() As Variant, outR As Long, nm As String, qty As Double, amt As Double, unitP As Double
    Dim conv As Double, how As String, status As String, diff As Double, dt As Variant
    Dim repMap As Collection, repCount() As Long, repKey() As String
    Dim cOK As Long, cAbove As Long, cBelow As Long, cNot As Long, cZero As Long, cNoPrice As Long, cRep As Long
    Dim out As Worksheet, notWs As Worksheet, difWs As Worksheet

    Set bws = ActiveSheet
    If Not crtTable(bws, bh, bLastR, bLastC) Then crtMsg "The active sheet is empty. Open the service breakdown first.", vbExclamation: Exit Sub
    Set pick = crtAskRange("The ACTIVE sheet is the service breakdown." & vbLf & vbLf & _
                           "Now click any cell in the TARIFF / contract price list" & vbLf & _
                           "(it can be on another sheet or in another open workbook).", "")
    If pick Is Nothing Then Exit Sub
    Set tws = crtSheetOf(pick)
    If tws.Name = bws.Name And crtBookOf(tws).Name = crtBookOf(bws).Name Then
        crtMsg "That is the breakdown sheet itself. Click a cell in the price list.", vbExclamation: Exit Sub
    End If
    If Not crtTable(tws, th, tLastR, tLastC) Then crtMsg "The price list sheet is empty.", vbExclamation: Exit Sub

    bName = crtFindCol(bws, bh, bLastC, COL_SERVICE)
    bSut = crtFindCol(bws, bh, bLastC, COL_SUT)
    bQty = crtFindCol(bws, bh, bLastC, COL_QTY)
    bAmt = crtFindCol(bws, bh, bLastC, COL_AMOUNT)
    bDate = crtFindCol(bws, bh, bLastC, COL_DATE)
    bPat = crtFindCol(bws, bh, bLastC, COL_PATIENT)
    tName = crtFindCol(tws, th, tLastC, COL_SERVICE)
    tCode = crtFindCol(tws, th, tLastC, COL_CODE)
    tSut = crtFindCol(tws, th, tLastC, COL_SUT)
    tPrice = crtFindCol(tws, th, tLastC, COL_PRICE)
    If tPrice = tName Then tPrice = 0

    msg = "Columns used:" & vbLf & _
          "Breakdown (" & bws.Name & ", header row " & bh & ")" & vbLf & _
          "  service: " & ColLabel(bws, bh, bName) & vbLf & _
          "  SUT code: " & ColLabel(bws, bh, bSut) & vbLf & _
          "  quantity: " & ColLabel(bws, bh, bQty) & vbLf & _
          "  amount: " & ColLabel(bws, bh, bAmt) & vbLf & _
          "  date / patient no (for repeats): " & ColLabel(bws, bh, bDate) & " / " & ColLabel(bws, bh, bPat) & vbLf & _
          "Price list (" & tws.Name & ", header row " & th & ")" & vbLf & _
          "  service: " & ColLabel(tws, th, tName) & vbLf & _
          "  code / SUT: " & ColLabel(tws, th, tCode) & " / " & ColLabel(tws, th, tSut) & vbLf & _
          "  price: " & ColLabel(tws, th, tPrice) & vbLf & vbLf & _
          "Yes = use these.  No = click the four main columns yourself.  Cancel = stop."
    Select Case crtMsg(msg, vbQuestion + vbYesNoCancel)
        Case vbYes
        Case vbNo
            bName = AskCol("Click the SERVICE NAME header in the breakdown.", bws, bh, bName): If bName = 0 Then Exit Sub
            bAmt = AskCol("Click the AMOUNT header in the breakdown.", bws, bh, bAmt): If bAmt = 0 Then Exit Sub
            tName = AskCol("Click the SERVICE NAME header in the price list.", tws, th, tName): If tName = 0 Then Exit Sub
            tPrice = AskCol("Click the PRICE header in the price list.", tws, th, tPrice): If tPrice = 0 Then Exit Sub
        Case Else
            Exit Sub
    End Select
    If bName = 0 Or bAmt = 0 Or tName = 0 Or tPrice = 0 Then
        crtMsg "The service name and amount (breakdown) and the service name and price (price list) are needed.", vbExclamation
        Exit Sub
    End If

    rateTxt = crtAskText("Exchange rate, if the breakdown is in TL and the price list in another currency" & vbLf & _
                         "(breakdown amount / rate = price-list currency, e.g. 43,85)." & vbLf & vbLf & _
                         "Leave empty if both use the same currency.", "")
    rateTxt = crtCleanText(rateTxt)
    If Len(rateTxt) > 0 Then
        If Not crtParseNumber(rateTxt, rate) Then
            If IsNumeric(rateTxt) Then rate = CDbl(rateTxt)
        End If
        If rate <= 0 Then crtMsg "Could not read the rate """ & rateTxt & """.", vbExclamation: Exit Sub
        curLbl = " (/" & rateTxt & ")"
    End If

    crtFast True
    On Error GoTo Fail
    crtStatus "Reading the price list..."
    ' ---- price list maps ----
    tv = crtValues(tws.Range(tws.Cells(1, 1), tws.Cells(tLastR, tLastC)))
    Set nameMap = New Collection: Set sutMap = New Collection
    ReDim tPriceVal(1 To tLastR): ReDim tPriceOk(1 To tLastR)
    For r = th + 1 To tLastR
        If Not IsBlankValue(tv(r, tName)) Then
            tPriceOk(r) = NumVal(tv(r, tPrice), tPriceVal(r))
            k = NormName(tv(r, tName))
            If crtIdx(nameMap, k) = 0 Then
                crtIdxAdd nameMap, k, r
            Else
                tDupNames = tDupNames + 1
            End If
            If tSut > 0 Then
                k = SutKey(tv(r, tSut))
                If Len(k) > 0 Then
                    If crtIdx(sutMap, k) = 0 Then crtIdxAdd sutMap, k, r
                End If
            End If
        End If
    Next r

    ' ---- breakdown rows ----
    crtStatus "Checking the breakdown..."
    bv = crtValues(bws.Range(bws.Cells(1, 1), bws.Cells(bLastR, bLastC)))
    ReDim o(1 To bLastR - bh + 1, 1 To 17)
    o(1, 1) = "Row": o(1, 2) = "Date": o(1, 3) = "Patient / protocol no": o(1, 4) = "Service (breakdown)"
    o(1, 5) = "SUT code": o(1, 6) = "Qty": o(1, 7) = "Amount": o(1, 8) = "Unit price" & curLbl
    o(1, 9) = "Matched by": o(1, 10) = "Service (price list)": o(1, 11) = "Code": o(1, 12) = "List price"
    o(1, 13) = "Difference / unit": o(1, 14) = "Difference total": o(1, 15) = "Status": o(1, 16) = "Repeat": o(1, 17) = "Repeat group"
    Set repMap = New Collection
    ReDim repCount(1 To bLastR): ReDim repKey(1 To bLastR)
    outR = 1
    For r = bh + 1 To bLastR
        If Not IsBlankValue(bv(r, bName)) Then
            outR = outR + 1
            nm = crtCleanText(CStr(crtSafe(bv(r, bName))))
            If bQty > 0 Then
                If Not NumVal(bv(r, bQty), qty) Then qty = 1
            Else
                qty = 1
            End If
            If Not NumVal(bv(r, bAmt), amt) Then amt = 0
            conv = amt
            If rate > 0 Then conv = amt / rate
            If qty <> 0 Then
                unitP = conv / qty
            Else
                unitP = conv
            End If

            t = crtIdx(nameMap, NormName(bv(r, bName)))
            how = ""
            If t > 0 Then
                how = "name"
            ElseIf bSut > 0 And tSut > 0 Then
                k = SutKey(bv(r, bSut))
                If Len(k) > 0 Then t = crtIdx(sutMap, k)
                If t > 0 Then how = "SUT code"
            End If

            o(outR, 1) = r
            If bDate > 0 Then o(outR, 2) = DateOnly(bv(r, bDate))
            If bPat > 0 Then o(outR, 3) = crtAsText(CStr(crtSafe(bv(r, bPat))))
            o(outR, 4) = crtAsText(nm)
            If bSut > 0 Then o(outR, 5) = crtAsText(CStr(crtSafe(bv(r, bSut))))
            o(outR, 6) = qty
            o(outR, 7) = amt
            o(outR, 8) = Round(unitP, 4)
            o(outR, 9) = IIf(t > 0, how, "-")
            If t = 0 Then
                status = "Not in price list": cNot = cNot + 1
            Else
                o(outR, 10) = crtAsText(crtCleanText(CStr(crtSafe(tv(t, tName)))))
                If tCode > 0 Then o(outR, 11) = crtAsText(CStr(crtSafe(tv(t, tCode))))
                If Not tPriceOk(t) Then
                    o(outR, 12) = crtAsText(CStr(crtSafe(tv(t, tPrice))))
                    status = "List price is not a number": cNoPrice = cNoPrice + 1
                Else
                    o(outR, 12) = tPriceVal(t)
                    If amt = 0 Then
                        status = "Zero amount (not billed?)": cZero = cZero + 1
                    Else
                        diff = unitP - tPriceVal(t)
                        o(outR, 13) = Round(diff, 4)
                        o(outR, 14) = Round(diff * qty, 2)
                        If Abs(diff) <= 0.01 Or Abs(diff) <= Abs(tPriceVal(t)) * TOLERANCE_PCT Then
                            status = "OK": cOK = cOK + 1
                        ElseIf diff > 0 Then
                            status = "Billed above list": cAbove = cAbove + 1
                        Else
                            status = "Billed below list": cBelow = cBelow + 1
                        End If
                    End If
                End If
            End If
            o(outR, 15) = status
            ' repeats: same patient, same day, same service
            If bPat > 0 And bDate > 0 Then
                k = crtKey(crtSafe(bv(r, bPat))) & "|" & DayKey(bv(r, bDate)) & "|" & NormName(bv(r, bName))
                repKey(outR) = k
                i = crtIdx(repMap, k)
                If i = 0 Then
                    crtIdxAdd repMap, k, outR
                    repCount(outR) = 1
                Else
                    repCount(i) = repCount(i) + 1
                End If
            End If
        End If
    Next r
    ' mark repeats
    If bPat > 0 And bDate > 0 Then
        n = 0
        For r = 2 To outR
            i = crtIdx(repMap, repKey(r))
            If i > 0 Then
                If repCount(i) > 1 Then
                    o(r, 16) = "Repeat (" & repCount(i) & "x)"
                    o(r, 17) = o(i, 1)          ' row of the first line of the group
                    If i <> r Then cRep = cRep + 1
                End If
            End If
        Next r
    End If
    If outR < 2 Then
        crtFast False
        crtMsg "No service lines found below the header row.", vbExclamation
        Exit Sub
    End If

    ' ---- write ----
    Set wb = crtBookOf(bws)
    Set out = crtNewSheet(wb, "Contract check", True)
    If out Is Nothing Then crtFast False: Exit Sub
    out.Range("A1").Resize(outR, 17).Value = o
    out.Range(out.Cells(2, 2), out.Cells(outR, 2)).NumberFormat = "dd.mm.yyyy"
    out.Range(out.Cells(2, 7), out.Cells(outR, 8)).NumberFormat = "#,##0.00"
    out.Range(out.Cells(2, 12), out.Cells(outR, 14)).NumberFormat = "#,##0.00"
    For r = 2 To outR
        Select Case o(r, 15)
            Case "OK": out.Cells(r, 15).Interior.Color = CRT_CLR_OK
            Case "Not in price list", "Billed above list": out.Cells(r, 15).Interior.Color = CRT_CLR_BAD
            Case Else: out.Cells(r, 15).Interior.Color = CRT_CLR_CHECK
        End Select
        If Len(CStr(o(r, 16))) > 0 Then out.Cells(r, 16).Interior.Color = CRT_CLR_DUP
    Next r
    crtFormatOutput out, outR, 17

    Set notWs = WriteNotInList(wb, o, outR, curLbl)
    Set difWs = WriteDifferences(wb, o, outR, curLbl)
    out.Activate
    crtFast False
    crtLog MACRO, out, (outR - 1) & " lines checked"

    msg = (outR - 1) & " service line(s) checked against " & tws.Name & ":" & vbLf & _
          "  OK: " & cOK & vbLf & _
          "  billed above list: " & cAbove & vbLf & _
          "  billed below list: " & cBelow & vbLf & _
          "  not in price list: " & cNot & vbLf
    If cZero > 0 Then msg = msg & "  zero amount: " & cZero & vbLf
    If cNoPrice > 0 Then msg = msg & "  list price not a number: " & cNoPrice & vbLf
    If cRep > 0 Then msg = msg & "  repeated lines (same patient, day, service): " & cRep & vbLf
    If tDupNames > 0 Then msg = msg & vbLf & tDupNames & " service name(s) appear twice in the price list; the first price was used."
    msg = msg & vbLf & "Sheets: ""Contract check"" (every line), ""Not in price list"" and ""Price differences"" (per service)."
    crtMsg msg, vbInformation
    Exit Sub
Fail:
    failMsg = Err.Description
    crtFast False
    crtMsg "Stopped: " & failMsg, vbExclamation
End Sub

Private Function WriteNotInList(ByVal wb As Workbook, o() As Variant, ByVal outR As Long, ByVal curLbl As String) As Worksheet
    Dim map As Collection, a() As Variant, n As Long, r As Long, i As Long, k As String, ws As Worksheet
    Set map = New Collection
    ReDim a(1 To outR, 1 To 7)
    a(1, 1) = "Service (breakdown)": a(1, 2) = "SUT code": a(1, 3) = "Lines": a(1, 4) = "Qty"
    a(1, 5) = "Amount": a(1, 6) = "First date": a(1, 7) = "Last date"
    n = 1
    For r = 2 To outR
        If o(r, 15) = "Not in price list" Then
            k = NormName(o(r, 4))
            i = crtIdx(map, k)
            If i = 0 Then
                n = n + 1: i = n: crtIdxAdd map, k, n
                a(i, 1) = o(r, 4): a(i, 2) = o(r, 5): a(i, 3) = 0: a(i, 4) = 0: a(i, 5) = 0
            End If
            a(i, 3) = a(i, 3) + 1
            a(i, 4) = a(i, 4) + o(r, 6)
            a(i, 5) = a(i, 5) + o(r, 7)
            If IsDate(o(r, 2)) And Not IsEmpty(o(r, 2)) Then
                If IsEmpty(a(i, 6)) Then
                    a(i, 6) = o(r, 2)
                ElseIf o(r, 2) < a(i, 6) Then
                    a(i, 6) = o(r, 2)
                End If
                If IsEmpty(a(i, 7)) Then
                    a(i, 7) = o(r, 2)
                ElseIf o(r, 2) > a(i, 7) Then
                    a(i, 7) = o(r, 2)
                End If
            End If
        End If
    Next r
    Set ws = crtNewSheet(wb, "Not in price list", False)
    If n = 1 Then
        ws.Range("A1").Value = "Every service line was found in the price list."
    Else
        SortRows a, n, 5, True
        ws.Range("A1").Resize(n, 7).Value = a
        ws.Range(ws.Cells(2, 5), ws.Cells(n, 5)).NumberFormat = "#,##0.00"
        ws.Range(ws.Cells(2, 6), ws.Cells(n, 7)).NumberFormat = "dd.mm.yyyy"
        crtFormatOutput ws, n, 7
    End If
    Set WriteNotInList = ws
End Function

Private Function WriteDifferences(ByVal wb As Workbook, o() As Variant, ByVal outR As Long, ByVal curLbl As String) As Worksheet
    Dim map As Collection, a() As Variant, n As Long, r As Long, i As Long, k As String, ws As Worksheet
    Set map = New Collection
    ReDim a(1 To outR, 1 To 8)
    a(1, 1) = "Service (breakdown)": a(1, 2) = "Service (price list)": a(1, 3) = "List price"
    a(1, 4) = "Billed unit price" & curLbl & " (average)": a(1, 5) = "Lines": a(1, 6) = "Qty"
    a(1, 7) = "Difference total": a(1, 8) = "Direction"
    n = 1
    For r = 2 To outR
        If o(r, 15) = "Billed above list" Or o(r, 15) = "Billed below list" Then
            k = NormName(o(r, 4)) & "|" & o(r, 15)
            i = crtIdx(map, k)
            If i = 0 Then
                n = n + 1: i = n: crtIdxAdd map, k, n
                a(i, 1) = o(r, 4): a(i, 2) = o(r, 10): a(i, 3) = o(r, 12): a(i, 4) = 0
                a(i, 5) = 0: a(i, 6) = 0: a(i, 7) = 0
                a(i, 8) = IIf(o(r, 15) = "Billed above list", "above", "below")
            End If
            a(i, 4) = a(i, 4) + o(r, 8)
            a(i, 5) = a(i, 5) + 1
            a(i, 6) = a(i, 6) + o(r, 6)
            a(i, 7) = a(i, 7) + o(r, 14)
        End If
    Next r
    For i = 2 To n
        a(i, 4) = Round(a(i, 4) / a(i, 5), 4)
    Next i
    Set ws = crtNewSheet(wb, "Price differences", False)
    If n = 1 Then
        ws.Range("A1").Value = "No price differences beyond the tolerance."
    Else
        SortRows a, n, 7, True
        ws.Range("A1").Resize(n, 8).Value = a
        ws.Range(ws.Cells(2, 3), ws.Cells(n, 4)).NumberFormat = "#,##0.00"
        ws.Range(ws.Cells(2, 7), ws.Cells(n, 7)).NumberFormat = "#,##0.00"
        crtFormatOutput ws, n, 8
    End If
    Set WriteDifferences = ws
End Function


' ============================================================
'  CRT_QuickSummary
' ============================================================
Public Sub CRT_QuickSummary()
    Dim pick As Range, vpick As Range, ws As Worksheet, hdrRow As Long, lastR As Long, lastC As Long
    Dim g1 As Long, g2 As Long, vc As Long, byMonth As Boolean, vals As Variant, r As Long, i As Long, n As Long
    Dim map As Collection, k1 As String, k2 As String, a() As Variant, x As Double, has As Boolean
    Dim nc As Long, out As Worksheet, ar As Range, totLines As Long, totSum As Double, defAddr As String
    Dim skippedTot As Boolean

    On Error Resume Next
    defAddr = ActiveCell.Address
    On Error GoTo 0
    Set pick = crtAskRange("Click the HEADER cell of the column to group by." & vbLf & _
                           "For two levels, select two header cells (hold Ctrl).", defAddr)
    If pick Is Nothing Then Exit Sub
    Set ws = crtSheetOf(pick)
    If Not crtTable(ws, hdrRow, lastR, lastC) Then Exit Sub
    For Each ar In pick.Areas
        For Each vpick In ar.Cells
            If g1 = 0 Then
                g1 = vpick.Column
            ElseIf g2 = 0 And vpick.Column <> g1 Then
                g2 = vpick.Column
            End If
        Next vpick
    Next ar
    If pick.Row <> hdrRow Then
        If crtMsg("The header row looks like row " & hdrRow & ". Use row " & pick.Row & " as the header row instead?", _
                  vbQuestion + vbYesNo) = vbYes Then hdrRow = pick.Row
    End If
    Set vpick = crtAskRange("Click the HEADER cell of the column to add up." & vbLf & "Cancel = count lines only.", "")
    If Not vpick Is Nothing Then vc = vpick.Column

    vals = crtValues(ws.Range(ws.Cells(1, 1), ws.Cells(lastR, lastC)))
    For r = hdrRow + 1 To lastR
        If Not IsBlankValue(vals(r, g1)) Then
            If VarType(vals(r, g1)) = vbDate Then
                If crtMsg("""" & ws.Cells(hdrRow, g1).Value & """ holds dates. Group them by month?", vbQuestion + vbYesNo) = vbYes Then byMonth = True
            End If
            Exit For
        End If
    Next r

    crtFast True
    Set map = New Collection
    ReDim a(1 To lastR + 2, 1 To 7)
    nc = IIf(g2 > 0, 7, 6)
    If vc = 0 Then nc = nc - 4
    If IsTotalsRow(vals, lastR, lastC) And lastR > hdrRow + 1 Then lastR = lastR - 1: skippedTot = True
    For r = hdrRow + 1 To lastR
        If Not RowBlank(vals, r, lastC) Then
            k1 = GroupText(vals(r, g1), byMonth)
            If g2 > 0 Then
                k2 = GroupText(vals(r, g2), False)
            Else
                k2 = ""
            End If
            i = crtIdx(map, crtKey(k1) & "|" & crtKey(k2))
            If i = 0 Then
                n = n + 1: i = n + 1
                crtIdxAdd map, crtKey(k1) & "|" & crtKey(k2), i
                a(i, 1) = crtAsText(k1): a(i, 2) = crtAsText(k2): a(i, 3) = 0: a(i, 4) = 0
            End If
            a(i, 3) = a(i, 3) + 1
            totLines = totLines + 1
            If vc > 0 Then
                If NumVal(vals(r, vc), x) Then
                    a(i, 4) = a(i, 4) + x
                    totSum = totSum + x
                    If IsEmpty(a(i, 6)) Then
                        a(i, 6) = x
                    ElseIf x < a(i, 6) Then
                        a(i, 6) = x
                    End If
                    If IsEmpty(a(i, 7)) Then
                        a(i, 7) = x
                    ElseIf x > a(i, 7) Then
                        a(i, 7) = x
                    End If
                    a(i, 5) = a(i, 5) + 1          ' numeric count, average fixed below
                End If
            End If
        End If
    Next r
    If n = 0 Then crtFast False: crtMsg "No data below the header row.", vbExclamation: Exit Sub
    For i = 2 To n + 1
        If vc > 0 And a(i, 5) > 0 Then
            a(i, 5) = a(i, 4) / a(i, 5)
        Else
            a(i, 5) = Empty
        End If
    Next i
    a(1, 1) = crtCleanText(CStr(ws.Cells(hdrRow, g1).Value)) & IIf(byMonth, " (month)", "")
    If g2 > 0 Then a(1, 2) = crtCleanText(CStr(ws.Cells(hdrRow, g2).Value))
    a(1, 3) = "Lines"
    If vc > 0 Then
        a(1, 4) = "Sum of " & crtCleanText(CStr(ws.Cells(hdrRow, vc).Value))
        a(1, 5) = "Average": a(1, 6) = "Min": a(1, 7) = "Max"
    End If
    If vc > 0 Then
        SortRows a, n + 1, 4, True
    Else
        SortRows a, n + 1, 3, True
    End If
    If byMonth And g2 = 0 Then SortRows a, n + 1, 1, False
    ' total row
    a(n + 2, 1) = "Total": a(n + 2, 3) = totLines
    If vc > 0 Then a(n + 2, 4) = totSum
    ' drop the empty second group column
    If g2 = 0 Then
        For i = 1 To n + 2
            For r = 2 To 6
                a(i, r) = a(i, r + 1)
            Next r
            a(i, 7) = Empty
        Next i
    End If
    Set out = crtNewSheet(crtBookOf(ws), crtUniqueSheetName(crtBookOf(ws), Left$(ws.Name, 22) & " summary"), False)
    out.Range("A1").Resize(n + 2, nc).Value = a
    out.Rows(n + 2).Font.Bold = True
    If vc > 0 Then out.Range(out.Cells(2, nc - 3), out.Cells(n + 2, nc)).NumberFormat = "#,##0.00"
    crtFormatOutput out, n + 1, nc
    crtFast False
    crtMsg n & " group(s) on sheet """ & out.Name & """." & _
           IIf(skippedTot, vbLf & "The last row looks like a totals row and was left out.", ""), vbInformation
End Sub


' ============================================================
'  CRT_CompareSheets
' ============================================================
Public Sub CRT_CompareSheets()
    Dim pa As Range, pb As Range, wa As Worksheet, wb2 As Worksheet, ha As Long, hb As Long
    Dim la As Long, ca As Long, lb As Long, cb As Long, va As Variant, vb As Variant
    Dim ka() As Long, kb() As Long, mapA As Collection, mapB As Collection, ar As Range, cel As Range
    Dim r As Long, c As Long, i As Long, j As Long, k As String, n As Long, nOnlyA As Long, nOnlyB As Long
    Dim nChanged As Long, nRowsChanged As Long, dupA As Long, dupB As Long, rowChanged As Boolean
    Dim colB() As Long, o() As Variant, maxOut As Long, out As Worksheet, defAddr As String

    On Error Resume Next
    defAddr = ActiveCell.Address
    On Error GoTo 0
    Set pa = crtAskRange("Comparing two versions of a table." & vbLf & vbLf & _
                         "Click the KEY column header on the FIRST (old) sheet, e.g. Hasta No or IslemKodu." & vbLf & _
                         "Select two header cells (hold Ctrl) for a two-column key.", defAddr)
    If pa Is Nothing Then Exit Sub
    Set pb = crtAskRange("Click the KEY column header on the SECOND (new) sheet" & vbLf & _
                         "(same key, in the same order if there are two).", "")
    If pb Is Nothing Then Exit Sub
    Set wa = crtSheetOf(pa): Set wb2 = crtSheetOf(pb)
    If Not crtTable(wa, ha, la, ca) Or Not crtTable(wb2, hb, lb, cb) Then Exit Sub
    ha = pa.Row: hb = pb.Row
    KeyCols pa, ka: KeyCols pb, kb
    If UBound(ka) <> UBound(kb) Then crtMsg "Pick the same number of key columns on both sheets.", vbExclamation: Exit Sub

    crtFast True
    va = crtValues(wa.Range(wa.Cells(1, 1), wa.Cells(la, ca)))
    vb = crtValues(wb2.Range(wb2.Cells(1, 1), wb2.Cells(lb, cb)))
    Set mapA = New Collection: Set mapB = New Collection
    For r = ha + 1 To la
        If Not RowBlank(va, r, ca) Then
            k = RowKey(va, r, ka)
            If crtIdx(mapA, k) = 0 Then
                crtIdxAdd mapA, k, r
            Else
                dupA = dupA + 1
            End If
        End If
    Next r
    For r = hb + 1 To lb
        If Not RowBlank(vb, r, cb) Then
            k = RowKey(vb, r, kb)
            If crtIdx(mapB, k) = 0 Then
                crtIdxAdd mapB, k, r
            Else
                dupB = dupB + 1
            End If
        End If
    Next r
    ' columns of A that also exist in B (by header)
    ReDim colB(1 To ca)
    For c = 1 To ca
        colB(c) = crtFindColExact(wb2, hb, cb, CStr(crtSafe(va(ha, c))))
    Next c

    maxOut = 200000
    ReDim o(1 To maxOut, 1 To 7)
    o(1, 1) = "Key": o(1, 2) = "Status": o(1, 3) = "Column": o(1, 4) = "First sheet": o(1, 5) = "Second sheet"
    o(1, 6) = "Row (first)": o(1, 7) = "Row (second)"
    n = 1
    For r = ha + 1 To la
        If Not RowBlank(va, r, ca) And n < maxOut Then
            k = RowKey(va, r, ka)
            If crtIdx(mapA, k) = r Then
                j = crtIdx(mapB, k)
                If j = 0 Then
                    n = n + 1: nOnlyA = nOnlyA + 1
                    o(n, 1) = crtAsText(KeyText(va, r, ka)): o(n, 2) = "Only in first": o(n, 6) = r
                Else
                    rowChanged = False
                    For c = 1 To ca
                        If colB(c) > 0 And Not IsKeyCol(c, ka) And n < maxOut Then
                            If Not Same(va(r, c), vb(j, colB(c))) Then
                                n = n + 1: nChanged = nChanged + 1: rowChanged = True
                                o(n, 1) = crtAsText(KeyText(va, r, ka)): o(n, 2) = "Changed"
                                o(n, 3) = crtAsText(crtCleanText(CStr(crtSafe(va(ha, c)))))
                                o(n, 4) = ShowV(va(r, c)): o(n, 5) = ShowV(vb(j, colB(c)))
                                o(n, 6) = r: o(n, 7) = j
                            End If
                        End If
                    Next c
                    If rowChanged Then nRowsChanged = nRowsChanged + 1
                End If
            End If
        End If
    Next r
    For r = hb + 1 To lb
        If Not RowBlank(vb, r, cb) And n < maxOut Then
            k = RowKey(vb, r, kb)
            If crtIdx(mapB, k) = r And crtIdx(mapA, k) = 0 Then
                n = n + 1: nOnlyB = nOnlyB + 1
                o(n, 1) = crtAsText(KeyText(vb, r, kb)): o(n, 2) = "Only in second": o(n, 7) = r
            End If
        End If
    Next r

    Set out = crtNewSheet(crtBookOf(wa), crtUniqueSheetName(crtBookOf(wa), "Comparison"), False)
    out.Range("A1").Resize(n, 7).Value = o
    For r = 2 To n
        Select Case o(r, 2)
            Case "Only in first": out.Cells(r, 2).Interior.Color = CRT_CLR_BAD
            Case "Only in second": out.Cells(r, 2).Interior.Color = CRT_CLR_OK
            Case Else: out.Cells(r, 2).Interior.Color = CRT_CLR_CHECK
        End Select
    Next r
    crtFormatOutput out, n, 7
    crtFast False
    crtMsg "Compared """ & wa.Name & """ (first) with """ & wb2.Name & """ (second):" & vbLf & _
           "  only in first: " & nOnlyA & vbLf & "  only in second: " & nOnlyB & vbLf & _
           "  rows with changes: " & nRowsChanged & " (" & nChanged & " changed value(s))" & vbLf & _
           IIf(dupA + dupB > 0, "  repeated keys ignored after the first: " & dupA & " / " & dupB & vbLf, "") & _
           IIf(n >= maxOut, "  (list cut at " & maxOut & " lines)" & vbLf, "") & _
           vbLf & "Columns are matched by header name; columns on only one sheet are not compared." & vbLf & _
           "Details on sheet """ & out.Name & """.", vbInformation
End Sub


' ============================================================
'  CRT_CurrencyColumn
' ============================================================
Public Sub CRT_CurrencyColumn()
    Const MACRO As String = "Currency Column"
    Dim pick As Range, ws As Worksheet, hdrRow As Long, lastR As Long, lastC As Long, ac As Long
    Dim txt As String, rate As Double, divide As Boolean, byDate As Boolean, dc As Long
    Dim rp As Range, rws As Worksheet, rh As Long, rl As Long, rc As Long, rv As Variant
    Dim rDates() As Double, rRates() As Double, nr As Long, vals As Variant, o() As Variant
    Dim r As Long, x As Double, d As Double, rr As Double, missing As Long, done As Long, hdr As String
    Dim defAddr As String

    On Error Resume Next
    defAddr = ActiveCell.Address
    On Error GoTo 0
    Set pick = crtAskRange("Click the HEADER cell of the amount column to convert.", defAddr)
    If pick Is Nothing Then Exit Sub
    Set ws = crtSheetOf(pick)
    If Not crtTable(ws, hdrRow, lastR, lastC) Then Exit Sub
    hdrRow = pick.Row: ac = pick.Column
    txt = crtCleanText(crtAskText("Rate:" & vbLf & _
                                  "  43,85    = multiply by 43,85" & vbLf & _
                                  "  /43,85   = divide by 43,85" & vbLf & _
                                  "  date     = each row's rate from a rates table (date | rate)", ""))
    If Len(txt) = 0 Then Exit Sub
    If LCase$(txt) = "date" Or LCase$(txt) = "tarih" Then
        byDate = True
        dc = crtFindCol(ws, hdrRow, lastC, "Islem Tarihi|Tarih|Date|Fatura Tarihi")
        Set rp = crtAskRange("Click the DATE column header of this table" & vbLf & _
                             "(suggested: " & ColLabel(ws, hdrRow, dc) & ").", IIf(dc > 0, ws.Cells(hdrRow, IIf(dc > 0, dc, 1)).Address, ""))
        If rp Is Nothing Then Exit Sub
        dc = rp.Column
        Set rp = crtAskRange("Click any cell in the RATES table (first column date, second column rate;" & vbLf & _
                             "it can be in another open workbook).", "")
        If rp Is Nothing Then Exit Sub
        Set rws = crtSheetOf(rp)
        If Not crtTable(rws, rh, rl, rc) Then Exit Sub
        rv = crtValues(rws.Range(rws.Cells(1, 1), rws.Cells(rl, IIf(rc < 2, 2, rc))))
        ReDim rDates(1 To rl): ReDim rRates(1 To rl)
        For r = rh + 1 To rl
            If DateNum(rv(r, 1), d) And NumVal(rv(r, 2), x) Then
                If x > 0 Then nr = nr + 1: rDates(nr) = d: rRates(nr) = x
            End If
        Next r
        If nr = 0 Then crtMsg "No date | rate rows found in that table.", vbExclamation: Exit Sub
        SortPairs rDates, rRates, nr
        hdr = crtCleanText(CStr(ws.Cells(hdrRow, ac).Value)) & " x rate of date"
    Else
        If Left$(txt, 1) = "/" Then divide = True: txt = Mid$(txt, 2)
        If Not crtParseNumber(txt, rate) Then
            If IsNumeric(txt) Then rate = CDbl(txt)
        End If
        If rate <= 0 Then crtMsg "Could not read the rate """ & txt & """.", vbExclamation: Exit Sub
        hdr = crtCleanText(CStr(ws.Cells(hdrRow, ac).Value)) & IIf(divide, " / ", " x ") & txt
    End If

    If crtMsg("A new column """ & hdr & """ will be inserted right of column " & crtColLetter(ac) & "." & vbLf & _
              "A backup copy of the sheet is made first. Continue?", vbQuestion + vbYesNo) <> vbYes Then Exit Sub
    crtBackupSheet ws, MACRO
    crtFast True
    On Error GoTo Fail
    vals = crtValues(ws.Range(ws.Cells(1, 1), ws.Cells(lastR, lastC)))
    ReDim o(1 To lastR - hdrRow, 1 To 1)
    For r = hdrRow + 1 To lastR
        If NumVal(vals(r, ac), x) Then
            If byDate Then
                If DateNum(vals(r, dc), d) Then
                    rr = RateOn(rDates, rRates, nr, d)
                    If rr > 0 Then
                        o(r - hdrRow, 1) = x * rr: done = done + 1
                    Else
                        missing = missing + 1
                    End If
                Else
                    missing = missing + 1
                End If
            ElseIf divide Then
                o(r - hdrRow, 1) = x / rate: done = done + 1
            Else
                o(r - hdrRow, 1) = x * rate: done = done + 1
            End If
        End If
    Next r
    ws.Columns(ac + 1).Insert
    ws.Cells(hdrRow, ac + 1).Value = hdr
    ws.Cells(hdrRow, ac + 1).Font.Bold = ws.Cells(hdrRow, ac).Font.Bold
    If lastR > hdrRow Then
        ws.Range(ws.Cells(hdrRow + 1, ac + 1), ws.Cells(lastR, ac + 1)).Value = o
        ws.Range(ws.Cells(hdrRow + 1, ac + 1), ws.Cells(lastR, ac + 1)).NumberFormat = "#,##0.00"
    End If
    ws.Columns(ac + 1).AutoFit
    crtFast False
    crtLog MACRO, ws, hdr & ": " & done & " values"
    crtMsg done & " value(s) converted into column " & crtColLetter(ac + 1) & "." & _
           IIf(missing > 0, vbLf & missing & " row(s) left empty (no date or no earlier rate).", ""), vbInformation
    Exit Sub
Fail:
    failMsg = Err.Description
    crtFast False
    crtMsg "Stopped: " & failMsg, vbExclamation
End Sub


' ============================================================
'  CRT_SplitByColumn
' ============================================================
Public Sub CRT_SplitByColumn()
    Const MAX_PARTS As Long = 200
    Dim pick As Range, ws As Worksheet, hdrRow As Long, lastR As Long, lastC As Long, sc As Long
    Dim vals As Variant, map As Collection, names() As String, rowsOf() As String, cnt() As Long
    Dim r As Long, i As Long, n As Long, k As String, mode As String, folder As String, sep As String
    Dim wb As Workbook, nb As Workbook, out As Worksheet, parts As Variant, o() As Variant, c As Long, j As Long
    Dim fmts() As String, widths() As Double, made As Long, defAddr As String, skippedTot As Boolean

    On Error Resume Next
    defAddr = ActiveCell.Address
    On Error GoTo 0
    Set pick = crtAskRange("Click the HEADER cell of the column to split by" & vbLf & _
                           "(for example the study, branch or month column).", defAddr)
    If pick Is Nothing Then Exit Sub
    Set ws = crtSheetOf(pick)
    If Not crtTable(ws, hdrRow, lastR, lastC) Then Exit Sub
    hdrRow = pick.Row: sc = pick.Column
    vals = crtValues(ws.Range(ws.Cells(1, 1), ws.Cells(lastR, lastC)))
    If IsTotalsRow(vals, lastR, lastC) And lastR > hdrRow + 1 Then lastR = lastR - 1: skippedTot = True
    Set map = New Collection
    ReDim names(1 To 1): ReDim rowsOf(1 To 1): ReDim cnt(1 To 1)
    For r = hdrRow + 1 To lastR
        If Not RowBlank(vals, r, lastC) Then
            k = GroupText(vals(r, sc), False)
            i = crtIdx(map, crtKey(k))
            If i = 0 Then
                n = n + 1
                If n > MAX_PARTS Then crtMsg "More than " & MAX_PARTS & " different values; pick another column.", vbExclamation: Exit Sub
                ReDim Preserve names(1 To n): ReDim Preserve rowsOf(1 To n): ReDim Preserve cnt(1 To n)
                names(n) = k: i = n: crtIdxAdd map, crtKey(k), n
            End If
            rowsOf(i) = rowsOf(i) & "," & r
            cnt(i) = cnt(i) + 1
        End If
    Next r
    If n = 0 Then crtMsg "No data below the header row.", vbExclamation: Exit Sub

    Set wb = crtBookOf(ws)
    mode = crtAskText(n & " different value(s) in """ & crtCleanText(CStr(ws.Cells(hdrRow, sc).Value)) & """." & vbLf & vbLf & _
                      "1 = one new sheet per value, in this workbook" & vbLf & _
                      "2 = one new file per value, saved next to this workbook" & vbLf & vbLf & _
                      "Values only; the original sheet is not changed.", "1")
    If mode = "2" Then
        If Len(wb.Path) = 0 Then crtMsg "Save this workbook first, so the files have a folder to go to.", vbExclamation: Exit Sub
        sep = Application.PathSeparator
        folder = wb.Path & sep & SafeName(FileStem(wb.Name) & " - split by " & crtCleanText(CStr(ws.Cells(hdrRow, sc).Value)))
        If crtMsg(n & " file(s) will be saved in" & vbLf & folder & vbLf & "Continue?", vbQuestion + vbYesNo) <> vbYes Then Exit Sub
        If Len(Dir$(folder, vbDirectory)) = 0 Then MkDir folder
    ElseIf mode <> "1" Then
        Exit Sub
    End If

    ReDim fmts(1 To lastC): ReDim widths(1 To lastC)
    For c = 1 To lastC
        widths(c) = ws.Columns(c).ColumnWidth
        If lastR > hdrRow Then fmts(c) = CStr(ws.Cells(hdrRow + 1, c).NumberFormat)
    Next c
    crtFast True
    On Error GoTo Fail
    For i = 1 To n
        crtStatus "Part " & i & " of " & n & "..."
        parts = Split(Mid$(rowsOf(i), 2), ",")
        ReDim o(1 To cnt(i) + 1, 1 To lastC)
        For c = 1 To lastC
            o(1, c) = vals(hdrRow, c)
        Next c
        For j = 0 To UBound(parts)
            r = CLng(parts(j))
            For c = 1 To lastC
                If VarType(vals(r, c)) = vbString Then
                    o(j + 2, c) = crtAsText(CStr(vals(r, c)))
                Else
                    o(j + 2, c) = vals(r, c)
                End If
            Next c
        Next j
        If mode = "1" Then
            Set out = crtNewSheet(wb, crtUniqueSheetName(wb, names(i)), False)
        Else
            Set nb = Workbooks.Add
            Application.DisplayAlerts = False
            Do While nb.Worksheets.Count > 1
                nb.Worksheets(nb.Worksheets.Count).Delete
            Loop
            Application.DisplayAlerts = True
            Set out = nb.Worksheets(1)
            out.Name = crtValidSheetName(names(i))
        End If
        out.Range("A1").Resize(cnt(i) + 1, lastC).Value = o
        For c = 1 To lastC
            If fmts(c) <> "General" And fmts(c) <> "Standard" And Len(fmts(c)) > 0 Then
                out.Range(out.Cells(2, c), out.Cells(cnt(i) + 1, c)).NumberFormat = fmts(c)
            End If
        Next c
        crtFormatOutput out, cnt(i) + 1, lastC
        For c = 1 To lastC
            out.Columns(c).ColumnWidth = widths(c)
        Next c
        If mode = "2" Then
            Application.DisplayAlerts = False
            nb.SaveAs Filename:=folder & sep & SafeName(names(i)) & ".xlsx", FileFormat:=51
            nb.Close False
            Application.DisplayAlerts = True
        End If
        made = made + 1
    Next i
    ws.Activate
    crtFast False
    crtMsg made & IIf(mode = "1", " sheet(s) added.", " file(s) saved in" & vbLf & folder) & _
           IIf(skippedTot, vbLf & "The last row looks like a totals row and was left out.", ""), vbInformation
    Exit Sub
Fail:
    failMsg = Err.Description
    Application.DisplayAlerts = True
    crtFast False
    crtMsg "Stopped after " & made & " part(s): " & failMsg, vbExclamation
End Sub


' ============================================================
'  Helpers
' ============================================================
' Number from a cell: real numbers, or text such as "1.234,56"
Private Function NumVal(ByVal v As Variant, ByRef d As Double) As Boolean
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    Select Case VarType(v)
        Case vbDouble, vbSingle, vbCurrency, vbLong, vbInteger, vbDecimal, vbByte
            d = CDbl(v): NumVal = True
        Case vbString
            NumVal = crtParseNumber(crtCleanText(CStr(v)), d)
    End Select
End Function

Private Function DateNum(ByVal v As Variant, ByRef d As Double) As Boolean
    Dim dt As Date
    If VarType(v) = vbDate Then
        d = Int(CDbl(v)): DateNum = True
    ElseIf VarType(v) = vbString Then
        If crtParseDate(CStr(v), dt) Then d = Int(CDbl(dt)): DateNum = True
    ElseIf IsNumeric(v) And Not IsEmpty(v) Then
        If v > 3000 And v < 80000 Then d = Int(CDbl(v)): DateNum = True
    End If
End Function

Private Function DateOnly(ByVal v As Variant) As Variant
    Dim d As Double
    If DateNum(v, d) Then
        DateOnly = CDate(d)
    Else
        DateOnly = crtAsText(CStr(crtSafe(v)))
    End If
End Function

Private Function DayKey(ByVal v As Variant) As String
    Dim d As Double
    If DateNum(v, d) Then
        DayKey = CStr(CLng(d))
    Else
        DayKey = crtKey(crtSafe(v))
    End If
End Function

' Service names compared without case, Turkish letters, punctuation or extra spaces
Private Function NormName(ByVal v As Variant) As String
    Dim s As String, ch As Variant
    s = crtKey(crtSafe(v))
    For Each ch In Array(".", ",", ";", ":", "(", ")", "/", "\", "-", "_", "'", """", "*", "+", "[", "]")
        s = Replace(s, CStr(ch), " ")
    Next ch
    NormName = crtCleanText(s)
End Function

Private Function SutKey(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then
        s = CStr(v)
    Else
        s = CStr(v)
    End If
    s = Replace(crtKey(s), " ", "")
    If s = "0" Or s = "NULL" Or s = "-" Then s = ""
    SutKey = s
End Function

Private Function ColLabel(ByVal ws As Worksheet, ByVal hdrRow As Long, ByVal c As Long) As String
    If c = 0 Then
        ColLabel = "(not found)"
    Else
        ColLabel = crtColLetter(c) & " """ & crtCleanText(CStr(crtSafe(ws.Cells(hdrRow, c).Value))) & """"
    End If
End Function

Private Function AskCol(ByVal prompt As String, ByVal ws As Worksheet, ByVal hdrRow As Long, ByVal suggested As Long) As Long
    Dim p As Range
    Set p = crtAskRange(prompt, IIf(suggested > 0, "'" & ws.Name & "'!" & ws.Cells(hdrRow, IIf(suggested > 0, suggested, 1)).Address, ""))
    If p Is Nothing Then Exit Function
    AskCol = p.Column
End Function

Private Function GroupText(ByVal v As Variant, ByVal byMonth As Boolean) As String
    Dim d As Double
    If IsBlankValue(v) Then GroupText = "(blank)": Exit Function
    If IsError(v) Then GroupText = "(error)": Exit Function
    If VarType(v) = vbDate Then
        If byMonth Then
            GroupText = Format$(v, "yyyy-mm")
        Else
            GroupText = Format$(v, "dd.mm.yyyy")
        End If
        Exit Function
    End If
    If byMonth And VarType(v) = vbString Then
        If DateNum(v, d) Then GroupText = Format$(CDate(d), "yyyy-mm"): Exit Function
    End If
    GroupText = crtCleanText(CStr(v))
End Function

' A last row with numbers but no text at all is taken as a totals row
Private Function IsTotalsRow(vals As Variant, ByVal r As Long, ByVal lastC As Long) As Boolean
    Dim c As Long, nums As Long, v As Variant
    For c = 1 To lastC
        v = vals(r, c)
        If Not IsBlankValue(v) Then
            If IsError(v) Then Exit Function
            If VarType(v) = vbString Then Exit Function
            If VarType(v) = vbDate Then Exit Function
            nums = nums + 1
        End If
    Next c
    IsTotalsRow = (nums > 0)
End Function

Private Function RowBlank(vals As Variant, ByVal r As Long, ByVal lastC As Long) As Boolean
    Dim c As Long
    For c = 1 To lastC
        If Not IsBlankValue(vals(r, c)) Then Exit Function
    Next c
    RowBlank = True
End Function

Private Sub KeyCols(ByVal p As Range, ByRef cols() As Long)
    Dim ar As Range, cel As Range, n As Long, i As Long, seen As Boolean
    ReDim cols(1 To 1)
    For Each ar In p.Areas
        For Each cel In ar.Cells
            seen = False
            For i = 1 To n
                If cols(i) = cel.Column Then seen = True
            Next i
            If Not seen And n < 3 Then
                n = n + 1
                ReDim Preserve cols(1 To n)
                cols(n) = cel.Column
            End If
        Next cel
    Next ar
End Sub

Private Function RowKey(vals As Variant, ByVal r As Long, cols() As Long) As String
    Dim i As Long, s As String, v As Variant, d As Double
    For i = 1 To UBound(cols)
        v = vals(r, cols(i))
        If VarType(v) = vbDate Then
            s = s & "|" & CStr(CDbl(v))
        ElseIf NumVal(v, d) Then
            s = s & "|" & CStr(d)
        Else
            s = s & "|" & crtKey(crtSafe(v))
        End If
    Next i
    RowKey = s
End Function

Private Function KeyText(vals As Variant, ByVal r As Long, cols() As Long) As String
    Dim i As Long, s As String
    For i = 1 To UBound(cols)
        If i > 1 Then s = s & " | "
        s = s & crtCleanText(CStr(crtSafe(vals(r, cols(i)))))
    Next i
    KeyText = s
End Function

Private Function IsKeyCol(ByVal c As Long, cols() As Long) As Boolean
    Dim i As Long
    For i = 1 To UBound(cols)
        If cols(i) = c Then IsKeyCol = True: Exit Function
    Next i
End Function

Private Function Same(ByVal a As Variant, ByVal b As Variant) As Boolean
    Dim x As Double, y As Double
    If IsError(a) Or IsError(b) Then Same = (IsError(a) And IsError(b)): Exit Function
    If IsBlankValue(a) And IsBlankValue(b) Then Same = True: Exit Function
    If VarType(a) = vbDate Or VarType(b) = vbDate Then
        If DateNum(a, x) And DateNum(b, y) Then Same = (Abs(CDbl(a) - CDbl(b)) < 0.000001): Exit Function
    End If
    If NumVal(a, x) And NumVal(b, y) Then Same = (Abs(x - y) <= 0.0000001 * (1 + Abs(x))): Exit Function
    Same = (crtCleanText(CStr(a)) = crtCleanText(CStr(b)))
End Function

Private Function ShowV(ByVal v As Variant) As Variant
    If IsError(v) Then
        ShowV = "#ERROR"
    ElseIf VarType(v) = vbString Then
        ShowV = crtAsText(CStr(v))
    Else
        ShowV = v
    End If
End Function

' Sorts rows 2..n of a 2-D array on one column (numbers, descending or ascending)
Private Sub SortRows(a() As Variant, ByVal n As Long, ByVal col As Long, ByVal descending As Boolean)
    Dim gap As Long, i As Long, j As Long, c As Long, tmp As Variant, nc As Long, swap As Boolean
    nc = UBound(a, 2)
    gap = (n - 1) \ 2
    Do While gap > 0
        For i = 2 + gap To n
            j = i
            Do While j - gap >= 2
                swap = Before(a(j, col), a(j - gap, col), descending)
                If Not swap Then Exit Do
                For c = 1 To nc
                    tmp = a(j, c): a(j, c) = a(j - gap, c): a(j - gap, c) = tmp
                Next c
                j = j - gap
            Loop
        Next i
        gap = gap \ 2
    Loop
End Sub

Private Function Before(ByVal x As Variant, ByVal y As Variant, ByVal descending As Boolean) As Boolean
    Dim xn As Boolean, yn As Boolean
    xn = IsNumeric(x) And Not IsEmpty(x) And VarType(x) <> vbString
    yn = IsNumeric(y) And Not IsEmpty(y) And VarType(y) <> vbString
    If xn And yn Then
        If descending Then
            Before = (x > y)
        Else
            Before = (x < y)
        End If
    ElseIf xn <> yn Then
        Before = xn                                    ' numbers before blanks/text
    Else
        If descending Then
            Before = (CStr(x) > CStr(y))
        Else
            Before = (CStr(x) < CStr(y))
        End If
    End If
End Function

Private Sub SortPairs(dts() As Double, rts() As Double, ByVal n As Long)
    Dim i As Long, j As Long, td As Double, tr As Double
    For i = 2 To n
        td = dts(i): tr = rts(i): j = i - 1
        Do While j >= 1
            If dts(j) <= td Then Exit Do
            dts(j + 1) = dts(j): rts(j + 1) = rts(j): j = j - 1
        Loop
        dts(j + 1) = td: rts(j + 1) = tr
    Next i
End Sub

' Rate of the latest date on or before d (0 if there is none)
Private Function RateOn(dts() As Double, rts() As Double, ByVal n As Long, ByVal d As Double) As Double
    Dim lo As Long, hi As Long, m As Long
    lo = 1: hi = n
    If d < dts(1) Then Exit Function
    Do While lo < hi
        m = (lo + hi + 1) \ 2
        If dts(m) <= d Then
            lo = m
        Else
            hi = m - 1
        End If
    Loop
    RateOn = rts(lo)
End Function

Private Function SafeName(ByVal s As String) As String
    Dim ch As Variant
    For Each ch In Array("\", "/", ":", "*", "?", """", "<", ">", "|", "[", "]")
        s = Replace(s, CStr(ch), "_")
    Next ch
    s = crtCleanText(s)
    If Len(s) = 0 Then s = "blank"
    SafeName = Left$(s, 80)
End Function

Private Function FileStem(ByVal fileName As String) As String
    Dim p As Long
    p = InStrRev(fileName, ".")
    If p > 1 Then
        FileStem = Left$(fileName, p - 1)
    Else
        FileStem = fileName
    End If
End Function
