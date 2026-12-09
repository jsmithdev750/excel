Option Explicit

' V11: Discover live chart start rows, extend to the selected summary row, and reserve pivot growth space.
' Keep Q71:X73 until the pivot needs room; then move the helper to AD:AK.
' Auto-select new month/year in both pivots without changing their caches.
' One-time repair for old SharePoint-linked October file: in Excel change both
' pivots to Sheet1!$A$1:$N$1048576, save, close. No COM cache rebind or rewrite.
' Preserve both pivots and their layouts; use local Sheet1 only.
' Monthly helper restores the original GETPIVOTDATA formula, with numeric Month/Year SUMIFS fallback.
' Uses Setting!A13 and already imported Convert data.
' Requires Windows desktop Excel. Never re-downloads or modifies earlier months.
Private mATBusy As Boolean
Private Const AT_FILE As String = "All trades Workbook.xlsx"

Public Sub InstallAllTradesButton()
    Dim ws As Worksheet, b As Button, a As Range
    Set ws = ThisWorkbook.Worksheets("Setting")
    If Len(Trim$(CStr(ws.Range("A13").Value2))) = 0 Then
        ws.Range("A13").Formula = "=""C:\Users\""&$B$5&""\Vanir Global Markets Pte Ltd\Vanir Team - Energy\Data and Models\Report Models_Current\Reports\JW Morning Commentaries"""
    End If
    Set a = ws.Range("D19")
    On Error Resume Next
    ws.Buttons("btnUpdateAllTrades").Delete
    On Error GoTo 0
    Set b = ws.Buttons.Add(a.Left, a.Top, 200, 30)
    b.Name = "btnUpdateAllTrades"
    b.Caption = "Update All Trades Workbook"
    b.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!UpdateAllTradesWorkbook"
    b.Placement = xlFreeFloating
End Sub

Public Sub UpdateAllTradesWorkbook()
    Dim st As Worksheet, cv As Worksheet, history As Worksheet, monthly As Worksheet, psh As Worksheet
    Dim target As Workbook, w As Workbook, fs As Object, p1 As PivotTable, p2 As PivotTable, pc As PivotCache
    Dim firstDay As Date, nextMonth As Date, d As Date, k As String, folder As String, path As String
    Dim backupDir As String, backupPath As String, stage As String, msg As String, added As Long
    Dim n As Long, i As Long, j As Long, last As Long, oldSummaryLast As Long, summaryRow As Long
    Dim existingN As Long, finalRow As Long, idx As Long, v As Variant, pv As Variant
    Dim raw As Variant, out As Variant, hist As Variant, cats As Variant, hdr As Variant
    Dim totals(0 To 6) As Double, priorTotals(0 To 6) As Double, total As Double, existingTotal As Double
    Dim oldEvents As Boolean, oldScreen As Boolean, oldCalc As XlCalculation, oldSecurity As Long
    Dim oldStatus As Variant, changed As Boolean, saved As Boolean, found As Long, latest As Date
    Dim monthKey As String, pivotCell As Range, pc2 As PivotCache
    Dim helper As Range, helperMonth As String, helperYear As String, pivotAnchor As String, helperAddress As String
    Dim pivotHeaderRow As Long, pivotMonthRow As Long, pivotFirstCol As Long, pivotLastCol As Long
    Dim pivotValueCol As Long, pivotAmount As Double, autoSaveState As Variant, autoSaveSupported As Boolean
    If mATBusy Then Exit Sub
    mATBusy = True
    On Error GoTo Failed
    stage = "Check selected month and Convert data"
    Set st = ThisWorkbook.Worksheets("Setting")
    Set cv = ThisWorkbook.Worksheets("Convert")
    st.Calculate
    If Not IsDate(st.Range("A3").Value) Then ATFail "Setting!A3 must be a valid date."
    d = CDate(st.Range("A3").Value)
    firstDay = DateSerial(Year(d), Month(d), 1)
    nextMonth = DateAdd("m", 1, firstDay)
    If DateValue(d) <> nextMonth - 1 Or nextMonth - 1 >= Date Then ATFail "Select a completed month-end in Setting!A2 first."
    monthKey = Format$(firstDay, "yyyy_mm")
    If Not ATMonthMatches(cv.Range("AL2").Value2, firstDay) Then ATFail "Convert!AL2 does not match the selected month. Run Download & Import EEX first."
    If ThisWorkbook.Date1904 Then ATFail "Unsupported 1904 date system."
    cats = Array("Day", "Week", "Weekend", "Month", "Quarter", "Season", "Fiscal Year")
    hdr = Array("Month", "Year", "Year_Month", "Date", "Time (in CET)", "Product", "Contract Type", "Contract Period", "Options Type", "Options Strike", "Price", "Volume (Lots)", "Volume (MWh)", "Trade Type")
    For j = 0 To 13
        If StrComp(Trim$(CStr(cv.Cells(1, 16 + j).Value2)), hdr(j), vbTextCompare) <> 0 Then ATFail "Unexpected Convert output header at column " & (16 + j)
    Next j
    n = cv.Cells(cv.Rows.Count, "B").End(xlUp).Row - 1
    If n < 1 Then ATFail "Convert has no imported trades."
    cv.Calculate
    raw = cv.Range("A2:N" & (n + 1)).Value2
    out = cv.Range("S2:AC" & (n + 1)).Value2
    For i = 1 To n
        If StrComp(Trim$(CStr(raw(i, 3))), "Japan Power", vbTextCompare) <> 0 Or _
           StrComp(Trim$(CStr(raw(i, 14))), "Complete", vbTextCompare) <> 0 Then ATFail "Non-completed or non-Japan Power trade in Convert row " & (i + 1)
        If Not IsNumeric(raw(i, 1)) Then ATFail "Invalid trade date in Convert row " & (i + 1)
        If Not ATMonthMatches(raw(i, 1), firstDay) Then ATFail "Trade outside selected month in Convert row " & (i + 1)
        For j = 1 To 11
            If IsError(out(i, j)) Then ATFail "Conversion error in Convert row " & (i + 1) & ", output column " & j
        Next j
        ' Preserve S:AC as converted, including the original dd-mmm-yy text date.
        ' Build A:C formulas explicitly; never rely on the last row as a template.
        If Len(Trim$(CStr(out(i, 1)))) = 0 Then ATFail "Missing converted date at Convert row " & (i + 1)
        idx = ATCategory(CStr(out(i, 4)), cats)
        If idx < 0 Then ATFail "Unknown contract category in Convert row " & (i + 1)
        If Not IsNumeric(out(i, 10)) Then ATFail "Non-numeric MWh in Convert row " & (i + 1)
        If CDbl(out(i, 10)) <= 0 Then ATFail "Invalid MWh in Convert row " & (i + 1)
        totals(idx) = totals(idx) + CDbl(out(i, 10))
        total = total + CDbl(out(i, 10))
    Next i
    If Not ATEqual(cv.Range("AT2").Value2, total) Then ATFail "Converted total differs from the saved import total in AT2. Re-import first."
    For j = 0 To 6
        If Not ATEqual(cv.Cells(2, 39 + j).Value2, totals(j)) Then ATFail "Converted category differs from saved import breakdown: " & cats(j)
    Next j

    stage = "Find existing All Trades workbook"
    folder = Trim$(CStr(st.Range("A13").Value2))
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not fs.FolderExists(folder) Then ATFail "Folder not found: " & folder
    path = fs.BuildPath(folder, AT_FILE)
    If Not fs.FileExists(path) Then ATFail "File not found: " & path & ". Check the filename and A13."
    For Each w In Application.Workbooks
        If StrComp(w.Name, AT_FILE, vbTextCompare) = 0 Or StrComp(w.FullName, path, vbTextCompare) = 0 Then ATFail "Close All trades Workbook.xlsx before running this macro."
    Next w
    If MsgBox("V11 - Update " & Format$(firstDay, "mmmm yyyy") & "?" & vbCrLf & path & vbCrLf & _
        Format$(n, "#,##0") & " completed trades; " & Format$(total, "#,##0.##") & " MWh." & vbCrLf & _
        "Confirm the Convert import covers the full month. A backup will be saved first.", vbOKCancel + vbQuestion) <> vbOK Then GoTo CleanUp

    oldEvents = Application.EnableEvents: oldScreen = Application.ScreenUpdating
    oldCalc = Application.Calculation: oldSecurity = Application.AutomationSecurity
    oldStatus = Application.StatusBar: changed = True
    Application.EnableEvents = False: Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual: Application.AutomationSecurity = 3
    Set target = Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=False, AddToMru:=False)
    If target.ReadOnly Then ATFail "All Trades is read-only or locked by another user."
    ' Disable automatic cloud saving before changing the workbook, if supported.
    On Error Resume Next
    Err.Clear
    autoSaveState = CallByName(target, "AutoSaveOn", VbGet)
    autoSaveSupported = (Err.Number = 0)
    Err.Clear
    On Error GoTo Failed
    If autoSaveSupported Then
        If CBool(autoSaveState) Then
            CallByName target, "AutoSaveOn", VbLet, False
            If CBool(CallByName(target, "AutoSaveOn", VbGet)) Then ATFail "Could not disable AutoSave. Turn it off before updating."
        End If
    End If
    If target.Date1904 Then ATFail "Unsupported 1904 date system in All Trades."
    Set history = target.Worksheets("Sheet1")
    Set psh = target.Worksheets("Sheet2")
    Set monthly = target.Worksheets("Sheet3")
    For j = 0 To 13
        If StrComp(Trim$(CStr(history.Cells(1, j + 1).Value2)), hdr(j), vbTextCompare) <> 0 Then ATFail "Unexpected Sheet1 header in column " & (j + 1)
    Next j
    Set p1 = psh.PivotTables("PivotTable1")
    Set p2 = monthly.PivotTables("PivotTable2")
    Set pc = p1.PivotCache
    Set pc2 = p2.PivotCache
    If pc.SourceType <> xlDatabase Or pc2.SourceType <> xlDatabase Then ATFail "Unexpected pivot source type."

    stage = "Check existing trade history"
    last = history.Cells(history.Rows.Count, "D").End(xlUp).Row
    If last < 2 Then ATFail "Sheet1 has no existing trade history."
    history.Calculate
    hist = history.Range("A2:N" & last).Value2
    For i = 1 To UBound(hist, 1)
        If IsError(hist(i, 3)) Then ATFail "Invalid Year_Month in Sheet1 row " & (i + 1)
        k = Trim$(CStr(hist(i, 3)))
        If Len(k) <> 7 Or Mid$(k, 5, 1) <> "_" Then ATFail "Missing or invalid Year_Month in Sheet1 row " & (i + 1)
        If StrComp(k, monthKey, vbBinaryCompare) > 0 Then ATFail "Sheet1 contains a later month. This macro is for extending the latest history only."
        If k = monthKey Then
            existingN = existingN + 1
            idx = ATCategory(CStr(hist(i, 7)), cats)
            If idx < 0 Or Not IsNumeric(hist(i, 13)) Then ATFail "Unexpected existing category or MWh in Sheet1 row " & (i + 1)
            existingTotal = existingTotal + CDbl(hist(i, 13))
            priorTotals(idx) = priorTotals(idx) + CDbl(hist(i, 13))
        Else
            d = DateSerial(CLng(Left$(k, 4)), CLng(Right$(k, 2)), 1)
            If d > latest Then latest = d
        End If
    Next i
    If existingN > 0 Then
        If existingN <> n Or Not ATEqual(existingTotal, total) Then ATFail "Selected month already exists but trade count/total differs. No rows were appended. Reconcile manually."
        For j = 0 To 6
            If Not ATEqual(priorTotals(j), totals(j)) Then ATFail "Existing month differs in " & cats(j) & ". Reconcile manually."
        Next j
    Else
        If latest <> DateAdd("m", -1, firstDay) Then ATFail "The trade history does not end in the previous month. Resolve the missing month first."
        If last + n > history.Rows.Count Then ATFail "Not enough rows in Sheet1."
        ' Explicit A:C formulas work whether the last row contains formulas or values.
    End If
    oldSummaryLast = monthly.Cells(monthly.Rows.Count, "A").End(xlUp).Row
    If oldSummaryLast < 2 Then ATFail "Monthly summary is empty."
    For i = 2 To oldSummaryLast
        If ATMonthMatches(monthly.Cells(i, "A").Value2, firstDay) Then summaryRow = i: found = found + 1
    Next i
    If found > 1 Then ATFail "Duplicate month in Sheet3 column A."
    If summaryRow = 0 Then
        If Not ATMonthMatches(monthly.Cells(oldSummaryLast, "A").Value2, DateAdd("m", -1, firstDay)) Then ATFail "Sheet3 summary must end at the previous month."
        summaryRow = oldSummaryLast + 1
        If Application.CountA(monthly.Range("A" & summaryRow & ":I" & summaryRow)) > 0 Or Len(CStr(monthly.Cells(summaryRow, "K").Value2)) > 0 Then ATFail "New monthly row is not empty."
    Else
        If summaryRow <> oldSummaryLast Then ATFail "Selected month is not the latest Sheet3 month."
        For j = 0 To 6
            v = monthly.Cells(summaryRow, 2 + j).Value2
            If Not IsEmpty(v) Then
                If Not ATEqual(v, totals(j)) Then ATFail "Existing summary differs in " & cats(j) & ". No values changed."
            End If
        Next j
    End If
    Set helper = ATFindHelper(monthly)
    If p2.TableRange2.Cells(1, 1).Address <> "$Q$47" Then ATFail "Expected Sheet3 pivot at Q47."

    ' Fail before appending any trades if the source still needs repair.
    stage = "Check local pivot sources before append"
    finalRow = last
    If existingN = 0 Then finalRow = last + n
    stage = stage & " - Sheet2"
    ATCheckLocalSource p1.PivotCache, history, finalRow
    stage = Replace(stage, " - Sheet2", " - Sheet3")
    ATCheckLocalSource p2.PivotCache, history, finalRow

    stage = "Create backup"
    backupDir = fs.BuildPath(folder, "_AllTrades_Backups")
    If Not fs.FolderExists(backupDir) Then fs.CreateFolder backupDir
    backupPath = fs.BuildPath(backupDir, "All trades Workbook_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & fs.GetBaseName(fs.GetTempName) & ".xlsx")
    fs.CopyFile path, backupPath, False
    stage = "Prepare Sheet3 helper and pivot growth space"
    Set helper = ATPrepareHelper(monthly, p2, helper, firstDay)
    stage = "Append completed trades"
    finalRow = last
    If existingN = 0 Then
        finalRow = last + n
        history.Range("A" & last & ":N" & last).Copy
        history.Range("A" & (last + 1) & ":N" & finalRow).PasteSpecial Paste:=xlPasteFormats
        Application.CutCopyMode = False
        ' Store date and contract period as text, matching the correct reference workbook.
        history.Range("D" & (last + 1) & ":D" & finalRow).NumberFormat = "@"
        history.Range("H" & (last + 1) & ":H" & finalRow).NumberFormat = "@"
        history.Range("D" & (last + 1)).Resize(n, 11).Value2 = out
        history.Range("A" & (last + 1) & ":A" & finalRow).FormulaR1C1 = "=MONTH(RC[3])"
        history.Range("B" & (last + 1) & ":B" & finalRow).FormulaR1C1 = "=YEAR(RC[2])"
        history.Range("C" & (last + 1) & ":C" & finalRow).FormulaR1C1 = "=RC[-1]&""_""&TEXT(RC[-2],""00"")"
        history.Range("A" & (last + 1) & ":C" & finalRow).Calculate
        If Application.CountIf(history.Range("C" & (last + 1) & ":C" & finalRow), monthKey) <> n Then ATFail "New Year_Month formulas did not calculate correctly."
        If Not ATEqual(Application.Sum(history.Range("M" & (last + 1) & ":M" & finalRow)), total) Then ATFail "Appended MWh total differs from Convert."
        added = n
    End If

    ' The local source was checked before any changes. Do not alter it.
    target.Activate
    history.Activate
    stage = "Refresh existing Sheet2 pivot"
    If Not p1.RefreshTable Then ATFail "Sheet2 pivot refresh returned False."
    stage = "Include selected month in Sheet2 Row Labels"
    With p1.PivotFields("Year_Month")
        .IncludeNewItemsInFilter = True
        .PivotItems(monthKey).Visible = True
    End With
    If Not p1.RefreshTable Then ATFail "Sheet2 pivot refresh after month selection returned False."
    stage = "Refresh existing Sheet3 pivot"
    If Not p2.RefreshTable Then ATFail "Sheet3 pivot refresh returned False."
    stage = "Include selected year and month in Sheet3"
    ATEnsureSheet3Month p2, firstDay
    stage = "Verify both local pivot sources after refresh"
    stage = stage & " - Sheet2"
    ATCheckLocalSource p1.PivotCache, history, finalRow
    stage = Replace(stage, " - Sheet2", " - Sheet3")
    ATCheckLocalSource p2.PivotCache, history, finalRow
    ' Do not require exact RecordCount: full-column sources may include a blank
    ' row or retained cache records. Verify selected-month totals below instead.
    stage = "Check Sheet3 pivot space"
    If Not Application.Intersect(p2.TableRange2, helper) Is Nothing Then ATFail "Sheet3 pivot overlaps the helper block. No changes saved."
    stage = "Verify Sheet2 selected-month Grand Total (" & monthKey & ")"
    ATLocatePivotMonth p1, monthKey, pivotHeaderRow, pivotMonthRow, pivotFirstCol, pivotLastCol
    pivotValueCol = ATPivotHeaderColumn(psh, pivotHeaderRow, pivotFirstCol, pivotLastCol, "Grand Total")
    If pivotValueCol = 0 Then ATFail "Grand Total column not visible in Sheet2 pivot. Enable row grand totals."
    Set pivotCell = psh.Cells(pivotMonthRow, pivotValueCol)
    If Not ATEqual(pivotCell.Value2, total) Then ATFail "Sheet2 " & pivotCell.Address(False, False) & " Grand Total differs from Convert. Expected " & Format$(total, "#,##0.##") & "; actual " & pivotCell.Text & ". Check source range and filters."
    stage = "Verify Sheet2 selected-month contract categories"
    For j = 0 To 6
        pivotValueCol = ATPivotHeaderColumn(psh, pivotHeaderRow, pivotFirstCol, pivotLastCol, CStr(cats(j)))
        pivotAmount = 0
        If pivotValueCol > 0 Then
            v = psh.Cells(pivotMonthRow, pivotValueCol).Value2
            If IsError(v) Then ATFail "Sheet2 pivot error for " & cats(j)
            If Not IsEmpty(v) Then
                If Len(CStr(v)) > 0 Then
                    If Not IsNumeric(v) Then ATFail "Non-numeric Sheet2 pivot amount for " & cats(j)
                    pivotAmount = CDbl(v)
                End If
            End If
        End If
        If Not ATEqual(pivotAmount, totals(j)) Then ATFail "Sheet2 pivot category mismatch for " & cats(j) & ": expected " & Format$(totals(j), "#,##0.##") & "; actual " & Format$(pivotAmount, "#,##0.##")
    Next j

    stage = "Verify Sheet3 selected-year/month pivot"
    ATVerifyYearMonthPivot p2, firstDay, cats, totals, total

    stage = "Update Sheet3 summary and verify category breakdown"
    ' Helper stays formula-driven wherever it is located. Original year/month
    ' selector cells are retained until the pivot needs more space.
    helper.Cells(1, 2).Value2 = Month(firstDay)
    If Len(CStr(helper.Cells(1, 3).Value2)) > 0 And helper.Cells(1, 3).Value2 <> "Year" Then ATFail "Helper year label cell is occupied."
    If Len(CStr(helper.Cells(1, 4).Value2)) > 0 And helper.Cells(1, 3).Value2 <> "Year" Then ATFail "Helper year selector cell is occupied."
    helper.Cells(1, 3).Value2 = "Year": helper.Cells(1, 4).Value2 = Year(firstDay)
    helperMonth = helper.Cells(1, 2).Address
    helperYear = helper.Cells(1, 4).Address
    pivotAnchor = p2.TableRange2.Cells(1, 1).Address
    For j = 0 To 6
        helper.Cells(3, 2 + j).Formula = _
            "=IFERROR(GETPIVOTDATA(""Volume (MWh)""," & pivotAnchor & ",""Month""," & helperMonth & _
            ",""Year""," & helperYear & ",""Contract Type"",""" & cats(j) & """)," & _
            "SUMIFS(Sheet1!$M$2:$M$" & finalRow & ",Sheet1!$A$2:$A$" & finalRow & "," & helperMonth & "," & _
            "Sheet1!$B$2:$B$" & finalRow & "," & helperYear & ",Sheet1!$G$2:$G$" & finalRow & ",""" & cats(j) & """))"
    Next j
    helper.Rows(3).Calculate
    stage = "Verify monthly category totals"
    For j = 0 To 6
        v = helper.Cells(3, 2 + j).Value2
        If Not ATEqual(v, totals(j)) Then ATFail "Monthly helper mismatch for " & cats(j) & _
            " at " & helper.Cells(3, 2 + j).Address(False, False) & _
            ". Expected " & Format$(totals(j), "#,##0.##") & _
            "; actual " & helper.Cells(3, 2 + j).Text & ". Check the helper formula and local Sheet1."
    Next j
    If summaryRow > oldSummaryLast Then
        monthly.Range("A" & oldSummaryLast & ":K" & oldSummaryLast).Copy
        monthly.Range("A" & summaryRow & ":K" & summaryRow).PasteSpecial Paste:=xlPasteFormats
        Application.CutCopyMode = False
        monthly.Cells(summaryRow, "A").Value = firstDay
        monthly.Cells(summaryRow, "K").Value = firstDay
    Else
        If IsEmpty(monthly.Cells(summaryRow, "K").Value2) Then monthly.Cells(summaryRow, "K").Value = firstDay
        If Not ATMonthMatches(monthly.Cells(summaryRow, "K").Value2, firstDay) Then ATFail "Sheet3 column K date mismatch."
    End If
    For j = 0 To 6
        If Not monthly.Cells(summaryRow, 2 + j).HasFormula Then
            monthly.Cells(summaryRow, 2 + j).Value2 = helper.Cells(3, 2 + j).Value2
        End If
    Next j
    If IsEmpty(monthly.Cells(summaryRow, "I").Value2) Then monthly.Cells(summaryRow, "I").Formula = "=SUM(B" & summaryRow & ":H" & summaryRow & ")"
    If Not monthly.Cells(summaryRow, "I").HasFormula Then ATFail "Existing Sheet3 column I is not a formula."
    monthly.Calculate
    For j = 0 To 6
        If Not ATEqual(monthly.Cells(summaryRow, 2 + j).Value2, totals(j)) Then ATFail "Sheet3 summary mismatch for " & cats(j)
    Next j
    If Not ATEqual(monthly.Cells(summaryRow, "I").Value2, total) Then ATFail "Sheet3 EEX total differs."
    ' Extend the two live charts to the actual summary row. Historical snapshots are untouched.
    stage = "Extend live Sheet3 charts"
    ATExtendCharts monthly, summaryRow

    stage = "Save existing workbook"
    helperAddress = helper.Address(False, False)
    target.Save
    saved = True
    target.Close SaveChanges:=False
    Set target = Nothing
    msg = Format$(firstDay, "mmmm yyyy") & " updated successfully." & vbCrLf & _
        "New rows appended: " & Format$(added, "#,##0") & vbCrLf & _
        "Total EEX: " & Format$(total, "#,##0.##") & " MWh" & vbCrLf & _
        "Sheet3 summary row: " & summaryRow & vbCrLf & "Month/year helper: " & helperAddress & vbCrLf & "Backup: " & backupPath
    If added = 0 Then msg = msg & vbCrLf & "Existing month matched count and category totals; no duplicate rows added."

    GoTo CleanUp
Failed:
    msg = "All Trades V11 stopped at " & stage & ": " & Err.Description & " (Error " & Err.Number & ")"
    If Len(path) > 0 Then msg = msg & vbCrLf & "Target: " & path
    If Not saved Then msg = msg & vbCrLf & "No intentional save was made. Workbook changes discarded."
    If Len(backupPath) > 0 Then msg = msg & vbCrLf & "Backup path: " & backupPath
    If stage Like "*local pivot sources*" Then msg = msg & vbCrLf & _
        "One-time repair: open the TEST All Trades file, select each pivot, then PivotTable Analyze > Change Data Source > Sheet1!$A$1:$N$1048576. Save and close, then retry. V11 never rebinds a cache."
CleanUp:
    On Error Resume Next
    If Not target Is Nothing Then target.Close SaveChanges:=False
    If changed Then
        Application.CutCopyMode = False
        Application.Calculation = oldCalc
        Application.AutomationSecurity = oldSecurity
        Application.EnableEvents = oldEvents
        Application.ScreenUpdating = oldScreen
        Application.StatusBar = oldStatus
    End If
    mATBusy = False
    On Error GoTo 0
    If Len(msg) > 0 Then
        If saved Then MsgBox msg, vbInformation Else MsgBox msg, vbExclamation
    End If
End Sub


' Locate the month within the refreshed visible pivot, not through the
' GetPivotData COM method. The supplied layout has one row field and a
' single category header row immediately above DataBodyRange.
Private Sub ATLocatePivotMonth(ByVal pt As PivotTable, ByVal monthKey As String, _
    ByRef headerRow As Long, ByRef monthRow As Long, ByRef firstCol As Long, ByRef lastCol As Long)
    Dim tr As Range, body As Range, ws As Worksheet, r As Long, v As Variant, matches As Long
    Set ws = pt.Parent
    Set tr = pt.TableRange1
    Set body = pt.DataBodyRange
    If body Is Nothing Then ATFail "Sheet2 pivot has no visible data rows."
    If pt.RowFields.Count <> 1 Then ATFail "Sheet2 pivot must have one row field: Year_Month."
    If StrComp(pt.RowFields(1).Name, "Year_Month", vbTextCompare) <> 0 Then ATFail "Sheet2 pivot row field must be Year_Month."
    firstCol = tr.Column
    lastCol = tr.Column + tr.Columns.Count - 1
    headerRow = body.Row - 1
    If headerRow < tr.Row Then ATFail "Cannot locate Sheet2 pivot category headers."
    For r = body.Row To tr.Row + tr.Rows.Count - 1
        v = ws.Cells(r, firstCol).Value2
        If Not IsError(v) Then
            If StrComp(Trim$(CStr(v)), monthKey, vbTextCompare) = 0 Then
                monthRow = r
                matches = matches + 1
            End If
        End If
    Next r
    If matches <> 1 Then ATFail "Expected one visible Sheet2 pivot row for " & monthKey & "; found " & matches & ". Check Year_Month filter and source range."
End Sub

Private Function ATPivotHeaderColumn(ByVal ws As Worksheet, ByVal headerRow As Long, _
    ByVal firstCol As Long, ByVal lastCol As Long, ByVal label As String) As Long
    Dim c As Long, v As Variant
    For c = firstCol To lastCol
        v = ws.Cells(headerRow, c).Value2
        If Not IsError(v) Then
            If StrComp(Trim$(CStr(v)), label, vbTextCompare) = 0 Then
                If ATPivotHeaderColumn <> 0 Then ATFail "Duplicate Sheet2 pivot header: " & label
                ATPivotHeaderColumn = c
            End If
        End If
    Next c
End Function

Private Sub ATCheckLocalSource(ByVal cache As PivotCache, ByVal history As Worksheet, ByVal requiredLastRow As Long)
    Dim src As String, qualifier As String, addressPart As String, splitAt As Long
    Dim localQualified As String, fullQualified As String, data As Variant
    Dim re As Object, hits As Object, maxRow As Long
    If cache.SourceType <> xlDatabase Then ATFail "Pivot is not a worksheet-based cache."
    data = cache.SourceData
    If IsArray(data) Then ATFail "Unsupported multi-range pivot source."
    src = Trim$(CStr(data))
    If Left$(src, 1) = "=" Then src = Mid$(src, 2)
    splitAt = InStrRev(src, "!")
    If splitAt = 0 Then ATFail "Expected local Sheet1 source. Actual: " & src
    qualifier = Left$(src, splitAt - 1)
    If Left$(qualifier, 1) = "'" And Right$(qualifier, 1) = "'" Then qualifier = Mid$(qualifier, 2, Len(qualifier) - 2)
    localQualified = "[" & history.Parent.Name & "]" & history.Name
    fullQualified = Left$(history.Parent.FullName, Len(history.Parent.FullName) - Len(history.Parent.Name)) & localQualified
    If StrComp(qualifier, history.Name, vbTextCompare) <> 0 And _
       StrComp(qualifier, localQualified, vbTextCompare) <> 0 And _
       StrComp(qualifier, fullQualified, vbTextCompare) <> 0 Then
        ATFail "Source does not identify the opened workbook's Sheet1. Actual: " & src
    End If
    ' Read the source bounds without converting or assigning PivotCache.SourceData.
    addressPart = UCase$(Replace(Trim$(Mid$(src, splitAt + 1)), "$", ""))
    If addressPart = "A:N" Or addressPart = "C1:C14" Then
        maxRow = history.Rows.Count
    Else
        Set re = CreateObject("VBScript.RegExp")
        re.Pattern = "^A1:N([0-9]+)$"
        If Not re.Test(addressPart) Then re.Pattern = "^R1C1:R([0-9]+)C14$"
        If Not re.Test(addressPart) Then ATFail "Expected Sheet1 A:N starting at row 1. Actual: " & src
        Set hits = re.Execute(addressPart)
        maxRow = CLng(hits(0).SubMatches(0))
    End If
    If maxRow < requiredLastRow Or maxRow > history.Rows.Count Then ATFail "Source does not cover required row " & requiredLastRow & ". Actual: " & src
End Sub

Private Sub ATFail(ByVal message As String)
    Err.Raise vbObjectError + 1850, "UpdateAllTradesWorkbook", message
End Sub

Private Function ATMonthMatches(ByVal v As Variant, ByVal monthStart As Date) As Boolean
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then
        If CDbl(v) >= CDbl(monthStart) And CDbl(v) < CDbl(DateAdd("m", 1, monthStart)) Then ATMonthMatches = True
    ElseIf IsDate(v) Then
        ATMonthMatches = (Format$(CDate(v), "yyyymm") = Format$(monthStart, "yyyymm"))
    End If
End Function

Private Function ATEqual(ByVal v As Variant, ByVal expected As Double) As Boolean
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If Not IsNumeric(v) Then Exit Function
    ATEqual = (Abs(CDbl(v) - expected) < 0.0001)
End Function

Private Function ATCategory(ByVal s As String, ByVal cats As Variant) As Long
    Dim i As Long
    ATCategory = -1
    For i = LBound(cats) To UBound(cats)
        If StrComp(Trim$(s), CStr(cats(i)), vbTextCompare) = 0 Then ATCategory = i: Exit Function
    Next i
End Function

Private Sub ATExtendCharts(ByVal ws As Worksheet, ByVal newLast As Long)
    ' These are the two live chart objects in the supplied workbook. Their
    ' starting rows and series columns are read from existing SERIES formulas.
    ' Historical snapshot charts are never selected or changed.
    Dim co As ChartObject
    Set co = ws.ChartObjects("Chart 1")
    ATUpdateLiveChart co, ws, 2, 8, newLast
    Set co = ws.ChartObjects("Chart 3")
    ATUpdateLiveChart co, ws, 9, 10, newLast
End Sub

Private Sub ATUpdateLiveChart(ByVal co As ChartObject, ByVal ws As Worksheet, _
    ByVal minCol As Long, ByVal maxCol As Long, ByVal newLast As Long)
    Dim j As Long, seriesCount As Long, firstRow() As Long, valueCol() As Long
    Dim x As Range, y As Range, ser As Series, used As Object
    Dim expectedX As String, expectedY As String
    seriesCount = co.Chart.SeriesCollection.Count
    If seriesCount <> maxCol - minCol + 1 Then ATFail co.Name & ": unexpected number of series."
    ReDim firstRow(1 To seriesCount)
    ReDim valueCol(1 To seriesCount)
    Set used = CreateObject("Scripting.Dictionary")
    ' Capture ALL ranges before updating any series. Excel can propagate shared
    ' XValues when the first series changes, so never discover during mutation.
    For j = 1 To seriesCount
        Set ser = co.Chart.SeriesCollection(j)
        ATGetChartRanges ser, ws, x, y
        If x.Column <> 1 Or y.Column < minCol Or y.Column > maxCol Then ATFail co.Name & ": unexpected chart data columns."
        If x.Row <> y.Row Or x.Row >= newLast Then ATFail co.Name & ": unexpected chart starting row."
        If x.Row + x.Rows.Count - 1 > newLast Or y.Row + y.Rows.Count - 1 > newLast Then ATFail co.Name & ": chart contains a later month."
        If Not IsDate(ws.Cells(x.Row, 1).Value) Or Not IsDate(ws.Cells(newLast, 1).Value) Then ATFail co.Name & ": chart dates are invalid."
        If used.Exists(CStr(y.Column)) Then ATFail co.Name & ": duplicate series column."
        used.Add CStr(y.Column), True
        firstRow(j) = x.Row: valueCol(j) = y.Column
    Next j
    For j = 1 To seriesCount
        Set ser = co.Chart.SeriesCollection(j)
        ' Only the existing series references change; keep its formatting.
        ser.Values = ws.Range(ws.Cells(firstRow(j), valueCol(j)), ws.Cells(newLast, valueCol(j)))
        ser.XValues = ws.Range(ws.Cells(firstRow(j), 1), ws.Cells(newLast, 1))
    Next j
    ' Verify after all mutations; no reliance on how many old ranges matched.
    For j = 1 To seriesCount
        Set ser = co.Chart.SeriesCollection(j)
        ATGetChartRanges ser, ws, x, y
        expectedX = ws.Range(ws.Cells(firstRow(j), 1), ws.Cells(newLast, 1)).Address
        expectedY = ws.Range(ws.Cells(firstRow(j), valueCol(j)), ws.Cells(newLast, valueCol(j))).Address
        If x.Address <> expectedX Or y.Address <> expectedY Then ATFail co.Name & ": series " & j & " did not bind to " & expectedX & " / " & expectedY & ". Actual: " & ser.Formula
    Next j
End Sub

Private Sub ATGetChartRanges(ByVal ser As Series, ByVal ws As Worksheet, ByRef x As Range, ByRef y As Range)
    Dim parts As Variant
    parts = Split(ser.Formula, ",")
    If UBound(parts) <> 3 Then ATFail "Expected a four-part SERIES formula with simple local ranges: " & ser.Formula
    Set x = ATChartRange(ws, CStr(parts(1)))
    Set y = ATChartRange(ws, CStr(parts(2)))
End Sub

Private Function ATChartRange(ByVal ws As Worksheet, ByVal refText As String) As Range
    Dim i As Long, q As String, addr As String, re As Object, localName As String, fullName As String, r As Range
    i = InStrRev(refText, "!")
    If i = 0 Then ATFail "Expected a local chart range: " & refText
    q = Trim$(Left$(refText, i - 1))
    If Left$(q, 1) = "'" And Right$(q, 1) = "'" Then q = Mid$(q, 2, Len(q) - 2)
    localName = "[" & ws.Parent.Name & "]" & ws.Name
    fullName = Left$(ws.Parent.FullName, Len(ws.Parent.FullName) - Len(ws.Parent.Name)) & localName
    If StrComp(q, ws.Name, vbTextCompare) <> 0 And StrComp(q, localName, vbTextCompare) <> 0 And StrComp(q, fullName, vbTextCompare) <> 0 Then ATFail "Chart range is not on local " & ws.Name & ": " & refText
    addr = Trim$(Mid$(refText, i + 1))
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "^\$?[A-Za-z]+\$?[0-9]+:\$?[A-Za-z]+\$?[0-9]+$"
    If Not re.Test(addr) Then ATFail "Unsupported chart range: " & refText
    Set r = ws.Range(addr)
    If r.Columns.Count <> 1 Then ATFail "Chart range must be one column: " & refText
    Set ATChartRange = r
End Function

Private Function ATFindHelper(ByVal ws As Worksheet) As Range
    ' Known template locations, not a growth-dependent data range. The second
    ' location is deliberately outside the pivot columns (Q:Z in the samples).
    Dim r As Range, candidate As Variant, matches As Long
    For Each candidate In Array("Q71:X73", "AD71:AK73")
        Set r = ws.Range(CStr(candidate))
        If CStr(r.Cells(1, 1).Value2) = "Month" And CStr(r.Cells(2, 2).Value2) = "Day" And CStr(r.Cells(2, 8).Value2) = "FY" Then
            Set ATFindHelper = r
            matches = matches + 1
        End If
    Next candidate
    If matches <> 1 Then ATFail "Expected one Sheet3 helper block at Q71:X73 or AD71:AK73. Found " & matches & "."
End Function

Private Function ATPrepareHelper(ByVal ws As Worksheet, ByVal pt As PivotTable, _
    ByVal helper As Range, ByVal selected As Date) As Range
    Dim pivotBottom As Long, destination As Range
    Set ATPrepareHelper = helper
    If helper.Column <> 17 Then Exit Function
    pivotBottom = pt.TableRange2.Row + pt.TableRange2.Rows.Count - 1
    ' Current data grows one month at a time. Move BEFORE refreshing a shared
    ' cache if clearance becomes small or a new year can expand a new group.
    If pivotBottom + 4 < helper.Row And Month(selected) <> 1 Then Exit Function
    Set destination = ws.Range("AD71:AK73")
    If Application.CountA(destination) <> 0 Then ATFail "Cannot move helper: AD71:AK73 is occupied. Clear or relocate that area first."
    If Not Application.Intersect(destination, pt.TableRange2) Is Nothing Then ATFail "Helper destination overlaps Sheet3 pivot."
    ' Cut rather than copy/delete so Excel can update dependent cell references.
    ' No entire rows are inserted; A:K and existing chart locations stay intact.
    helper.Cut Destination:=destination
    Application.CutCopyMode = False
    Set ATPrepareHelper = destination
End Function

Private Function ATVisibleYearMonthRow(ByVal pt As PivotTable, ByVal selected As Date) As Long
    Dim tr As Range, ws As Worksheet, r As Long, y As Long, v As Variant, n As Double
    Set tr = pt.TableRange1
    Set ws = pt.Parent
    For r = tr.Row + 2 To tr.Row + tr.Rows.Count - 1
        v = ws.Cells(r, tr.Column).Value2
        If Not IsError(v) Then
            If IsNumeric(v) And Len(CStr(v)) > 0 Then
                n = CDbl(v)
                If n >= 1900 And n <= 2200 Then
                    y = CLng(n)
                ElseIf y = Year(selected) And n = Month(selected) Then
                    ATVisibleYearMonthRow = r
                    Exit Function
                End If
            End If
        End If
    Next r
End Function

Private Function ATRowField(ByVal pt As PivotTable, ByVal sourceName As String) As PivotField
    Dim pf As PivotField
    For Each pf In pt.RowFields
        If StrComp(pf.SourceName, sourceName, vbTextCompare) = 0 Or StrComp(pf.Name, sourceName, vbTextCompare) = 0 Then
            Set ATRowField = pf
            Exit Function
        End If
    Next pf
    ATFail "Cannot locate Sheet3 row field " & sourceName & ". Check the pivot uses Year and Month."
End Function

Private Sub ATEnsureSheet3Month(ByVal pt As PivotTable, ByVal selected As Date)
    Dim yearField As PivotField, monthField As PivotField, yearItem As PivotItem, monthItem As PivotItem
    ' If already visible, do nothing. Preserve the working November layout.
    If ATVisibleYearMonthRow(pt, selected) > 0 Then Exit Sub
    Set yearField = ATRowField(pt, "Year")
    Set monthField = ATRowField(pt, "Month")
    yearField.IncludeNewItemsInFilter = True
    monthField.IncludeNewItemsInFilter = True
    Set yearItem = yearField.PivotItems(CStr(Year(selected)))
    Set monthItem = monthField.PivotItems(CStr(Month(selected)))
    yearItem.Visible = True
    monthItem.Visible = True
    yearItem.ShowDetail = True
    If Not pt.RefreshTable Then ATFail "Sheet3 refresh after selecting year/month returned False."
    ' Existing visible-value validation below still checks the exact totals.
End Sub

' Verify the visible worksheet layout rather than the COM RowFields order or captions.
' Both supplied workbooks use Q47:Z..., with year and month labels in column Q.
Private Sub ATVerifyYearMonthPivot(ByVal pt As PivotTable, ByVal selected As Date, _
    ByVal cats As Variant, ByRef totals() As Double, ByVal total As Double)
    Dim tr As Range, ws As Worksheet, r As Long, y As Long, v As Variant
    Dim headerRow As Long, c As Long, j As Long, monthRow As Long, lastRow As Long
    Dim amount As Double, categorySum As Double, label As String, seen As String
    Set ws = pt.Parent
    Set tr = pt.TableRange1
    If tr.Row <> 47 Or tr.Column <> 17 Then ATFail "Sheet3 pivot does not start at Q47."
    headerRow = tr.Row + 1
    lastRow = tr.Row + tr.Rows.Count - 1
    ' The actual saved worksheets place the category labels at row 48 and the
    ' year and month labels in Q. This is independent of RowFields enumeration.
    For r = headerRow + 1 To lastRow
        v = ws.Cells(r, tr.Column).Value2
        If Not IsError(v) Then
            label = Trim$(CStr(v))
            If Len(label) > 0 Then
                seen = seen & label & ", "
                If IsNumeric(label) Then
                    If CDbl(label) >= 1900 And CDbl(label) <= 2200 Then
                        y = CLng(label)
                    ElseIf y = Year(selected) And CDbl(label) = Month(selected) Then
                        If monthRow <> 0 Then ATFail "Duplicate selected month in Sheet3 pivot."
                        monthRow = r
                    End If
                End If
            End If
        End If
    Next r
    If monthRow = 0 Then ATFail "Sheet3 selected year/month is not visible: " & Format$(selected, "yyyy-mm") & _
        ". Expand the selected year and tick the month in Sheet3. Visible labels: " & seen
    For j = 0 To 6
        c = ATPivotHeaderColumn(ws, headerRow, tr.Column, tr.Column + tr.Columns.Count - 1, CStr(cats(j)))
        amount = 0
        If c > 0 Then
            v = ws.Cells(monthRow, c).Value2
            If IsError(v) Then ATFail "Sheet3 pivot category error: " & cats(j)
            If Len(CStr(v)) > 0 Then
                If Not IsNumeric(v) Then ATFail "Non-numeric Sheet3 pivot category: " & cats(j)
                amount = CDbl(v)
            End If
        End If
        If Not ATEqual(amount, totals(j)) Then ATFail "Sheet3 pivot category differs: " & cats(j) & _
            ". Expected " & Format$(totals(j), "#,##0.##") & "; actual " & Format$(amount, "#,##0.##")
        categorySum = categorySum + amount
    Next j
    If Not ATEqual(categorySum, total) Then ATFail "Sheet3 sum of seven categories differs from Convert."
    ' Grand Total also includes any other contract types; check it independently.
    c = ATPivotHeaderColumn(ws, headerRow, tr.Column, tr.Column + tr.Columns.Count - 1, "Grand Total")
    If c = 0 Then ATFail "Sheet3 Grand Total column missing."
    If Not ATEqual(ws.Cells(monthRow, c).Value2, total) Then ATFail "Sheet3 pivot Grand Total differs from Convert."
End Sub
