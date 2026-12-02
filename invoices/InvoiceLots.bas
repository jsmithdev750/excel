Attribute VB_Name = "InvoiceLots"
Option Explicit

Public Function InvoiceLotsFlag(ByVal v As Variant) As Boolean
    If IsError(v) Or IsNull(v) Then Exit Function
    Select Case UCase$(Trim$(CStr(v)))
        Case "TRUE", "YES", "Y", "1": InvoiceLotsFlag = True
    End Select
End Function

Private Function LotsSheet(ByVal wb As Workbook, ByVal name As String) As Worksheet
    On Error Resume Next
    Set LotsSheet = wb.Worksheets(name)
    On Error GoTo 0
End Function

Private Function LotsMonthMatches(ByVal wb As Workbook, ByVal invoiceMonth As Date) As Boolean
    Dim ws As Worksheet, v As Variant
    Set ws = LotsSheet(wb, "Filter Setting")
    If ws Is Nothing Then Exit Function
    v = ws.Range("A1").Value
    If Not IsDate(v) Then Exit Function
    LotsMonthMatches = (Format$(CDate(v), "yyyymm") = Format$(invoiceMonth, "yyyymm"))
End Function

Private Function FindLotsDeals(ByVal wsData As Worksheet) As Worksheet
    Dim wb As Workbook, ws As Worksheet, found As Worksheet
    Dim invoiceMonth As Variant
    invoiceMonth = ThisWorkbook.Worksheets("Settings").Range("B2").Value
    If Not IsDate(invoiceMonth) Then
        Err.Raise vbObjectError + 4200, "InvoiceLots", "Invalid invoice month in Settings!B2."
    End If
    ' VGMJ normally receives its data from the monthly invoice data workbook.
    Set ws = LotsSheet(wsData.Parent, "Deals")
    If Not ws Is Nothing Then
        If LotsMonthMatches(wsData.Parent, CDate(invoiceMonth)) Then
            Set FindLotsDeals = ws
            Exit Function
        End If
    End If
    ' GST and Non-GST source rows are in separate invoice system workbooks.
    ' Use the matching monthly invoice data workbook already open in Excel.
    For Each wb In Application.Workbooks
        If InStr(1, wb.Name, "invoice data", vbTextCompare) > 0 Then
            If LotsMonthMatches(wb, CDate(invoiceMonth)) Then
                Set ws = LotsSheet(wb, "Deals")
                If Not ws Is Nothing Then
                    If Not found Is Nothing Then
                        Err.Raise vbObjectError + 4201, "InvoiceLots", _
                            "More than one invoice data workbook is open for the selected month. Close the extra copy."
                    End If
                    Set found = ws
                End If
            End If
        End If
    Next wb
    If found Is Nothing Then
        Err.Raise vbObjectError + 4202, "InvoiceLots", _
            "Open the invoice data workbook for " & Format$(CDate(invoiceMonth), "mmmm yyyy") & _
            " with a Deals sheet and matching Filter Setting!A1."
    End If
    Set FindLotsDeals = found
End Function

Public Function GetInvoiceLotValues(ByVal wsData As Worksheet, _
    ByVal startRow As Long, ByVal endRow As Long) As Variant
    Dim wsDeals As Worksheet, wanted As Object, lots As Object
    Dim records As Variant, results() As Variant, v As Variant
    Dim ref As String, r As Long, lastRow As Long, k As Variant
    Set wsDeals = FindLotsDeals(wsData)
    If StrComp(Trim$(CStr(wsDeals.Range("A1").Value2)), "file_ref", vbTextCompare) <> 0 Or _
       StrComp(Trim$(CStr(wsDeals.Range("I1").Value2)), "lots", vbTextCompare) <> 0 Then
        Err.Raise vbObjectError + 4203, "InvoiceLots", "Deals must contain file_ref in A1 and lots in I1."
    End If
    Set wanted = CreateObject("Scripting.Dictionary")
    Set lots = CreateObject("Scripting.Dictionary")
    wanted.CompareMode = vbTextCompare
    lots.CompareMode = vbTextCompare
    For r = startRow To endRow
        ref = Trim$(CStr(wsData.Cells(r, "A").Value2))
        If Len(ref) = 0 Then Err.Raise vbObjectError + 4204, "InvoiceLots", "Missing File Ref at invoice row " & r
        wanted(ref) = True
    Next r
    lastRow = wsDeals.Cells(wsDeals.Rows.Count, "A").End(xlUp).Row
    If lastRow >= 2 Then
        records = wsDeals.Range("A2:I" & lastRow).Value2
        For r = 1 To UBound(records, 1)
            ref = Trim$(CStr(records(r, 1)))
            If wanted.Exists(ref) Then
                v = records(r, 9)
                If IsError(v) Then Err.Raise vbObjectError + 4205, "InvoiceLots", "Invalid Lots for File Ref " & ref
                If Len(Trim$(CStr(v))) = 0 Or Not IsNumeric(v) Then
                    Err.Raise vbObjectError + 4205, "InvoiceLots", "Missing or invalid Lots for File Ref " & ref
                End If
                If lots.Exists(ref) Then
                    If CDbl(lots(ref)) <> CDbl(v) Then
                        Err.Raise vbObjectError + 4206, "InvoiceLots", "Conflicting Lots for File Ref " & ref
                    End If
                Else
                    lots.Add ref, CDbl(v)
                End If
            End If
        Next r
    End If
    For Each k In wanted.Keys
        If Not lots.Exists(k) Then
            Err.Raise vbObjectError + 4207, "InvoiceLots", _
                "No Lots found for File Ref " & k & ". Refresh Deals and include any prior-month billed trades."
        End If
    Next k
    ReDim results(1 To endRow - startRow + 1, 1 To 1)
    For r = startRow To endRow
        ref = Trim$(CStr(wsData.Cells(r, "A").Value2))
        results(r - startRow + 1, 1) = lots(ref)
    Next r
    GetInvoiceLotValues = results
End Function

Public Sub AppendInvoiceLots(ByVal ws As Worksheet, ByVal lotValues As Variant, _
    ByVal targetCol As Long)
    Dim rowCount As Long, header As String
    rowCount = UBound(lotValues, 1)
    header = Trim$(CStr(ws.Cells(1, targetCol).Value2))
    If Len(header) > 0 And StrComp(header, "Lots", vbTextCompare) <> 0 Then
        ws.Columns(targetCol).Insert Shift:=xlToRight, CopyOrigin:=xlFormatFromLeftOrAbove
    End If
    ws.Cells(1, targetCol - 1).Copy
    ws.Cells(1, targetCol).PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False
    ws.Cells(1, targetCol).Value = "Lots"
    With ws.Cells(2, targetCol).Resize(rowCount, 1)
        .NumberFormat = "General"
        .Value2 = lotValues
    End With
    ws.Columns(targetCol).AutoFit
    If ws.Columns(targetCol).ColumnWidth < 10 Then ws.Columns(targetCol).ColumnWidth = 10
    If ws.AutoFilterMode Then
        ws.AutoFilterMode = False
        ws.Range(ws.Cells(1, 1), ws.Cells(rowCount + 1, targetCol)).AutoFilter
    End If
End Sub
