Attribute VB_Name = "Module3"
Option Explicit

' Run this macro independently, or call it from RefreshReportQueries.
' Refreshes Mkt_Share synchronously before copying selected-month values.
' Only D:E and F:G of the matching monthly row are changed.
Public Sub UpdateEEXTradingVolumes()
    On Error GoTo Failed
    UpdateEEXTradingVolumesCore True
    Exit Sub
Failed:
    MsgBox "EEX trading volumes update failed: " & Err.Description, vbExclamation
End Sub

' Call this from RefreshReportQueries; errors propagate to its existing handler.
Public Sub UpdateEEXTradingVolumesAfterRefresh()
    UpdateEEXTradingVolumesCore False
End Sub

Private Sub UpdateEEXTradingVolumesCore(ByVal showMessage As Boolean)
    Dim wb As Workbook, ws As Worksheet, tbl As ListObject
    Dim selectedDate As Date, monthStart As Date, queryDate As Variant
    Dim r As Long, targetRow As Long, matches As Long
    Dim v As Variant, b As Variant, cellDate As Variant
    Dim output(1 To 1, 1 To 2) As Variant
    Dim succeeded As Boolean

    Set wb = ThisWorkbook
    wb.Worksheets("Setting").Calculate
    If Not IsDate(wb.Worksheets("Setting").Range("A3").Value) Then
        Err.Raise vbObjectError + 801, , "Setting!A3 must contain a date."
    End If
    selectedDate = CDate(wb.Worksheets("Setting").Range("A3").Value)
    monthStart = DateSerial(Year(selectedDate), Month(selectedDate), 1)
    Set ws = wb.Worksheets("EEX Trading Volumes")

    ' Monthly section only; never write into quarterly/annual summary rows.
    For r = 6 To 65
        cellDate = ws.Cells(r, "B").Value
        If IsDate(cellDate) Then
            If DateSerial(Year(CDate(cellDate)), Month(CDate(cellDate)), 1) = monthStart Then
                targetRow = r
                matches = matches + 1
            End If
        End If
    Next r
    If matches <> 1 Then Err.Raise vbObjectError + 802, , _
        "Expected exactly one matching month in EEX Trading Volumes!B6:B65. Extend the monthly section and this range for 2027 onwards."

    Set tbl = wb.Worksheets("Mkt Share").ListObjects("Mkt_Share")
    succeeded = tbl.QueryTable.Refresh(BackgroundQuery:=False)
    If Not succeeded Then Err.Raise vbObjectError + 803, , "Mkt Share query refresh was cancelled or failed."
    Application.CalculateUntilAsyncQueriesDone
    If tbl.ListRows.count <> 1 Then Err.Raise vbObjectError + 804, , "Expected one monthly query result."

    queryDate = tbl.ListColumns("Month").DataBodyRange.Cells(1, 1).Value
    If Not IsDate(queryDate) Then Err.Raise vbObjectError + 805, , "Query did not return a valid month date."
    If CDate(queryDate) <> monthStart Then Err.Raise vbObjectError + 806, , "Query month does not match Setting!A3."
    v = tbl.ListColumns("Vanir MWh").DataBodyRange.Cells(1, 1).Value
    b = tbl.ListColumns("Bilateral MWh").DataBodyRange.Cells(1, 1).Value
    If IsError(v) Or IsError(b) Then Err.Raise vbObjectError + 807, , "Query contains errors."
    If IsEmpty(v) Or IsEmpty(b) Then Err.Raise vbObjectError + 808, , "Query returned a blank volume."
    If Not IsNumeric(v) Or Not IsNumeric(b) Then Err.Raise vbObjectError + 809, , "Query volumes must be numeric."

    output(1, 1) = CDbl(v)
    output(1, 2) = CDbl(b)
    ws.Cells(targetRow, "D").Resize(1, 2).Value = output
    ' Keep C untouched. No calculated share until EEX total is available.
    ws.Cells(targetRow, "F").FormulaR1C1 = "=IF(AND(ISNUMBER(RC[-3]),ISNUMBER(RC[-1])),RC[-3]-RC[-1],"""")"
    ws.Cells(targetRow, "G").FormulaR1C1 = "=IFERROR(IF(AND(ISNUMBER(RC[-3]),ISNUMBER(RC[-1]),RC[-1]>0),RC[-3]/RC[-1],""""),"""")"
    ws.Calculate
    If showMessage Then MsgBox Format(monthStart, "mmm yyyy") & " updated." & vbCrLf & _
           "Vanir MWh: " & Format(v, "#,##0") & vbCrLf & _
           "Bilateral MWh: " & Format(b, "#,##0"), vbInformation
End Sub

