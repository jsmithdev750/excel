Option Explicit

' New standard module only. See Monthly_Report_Clone_README.md for 3 success hooks.
' Windows desktop Excel 365. No writes to previous report or existing output.
Public ReportBuildStageOK As Boolean
Private mReportBuildBusy As Boolean
Private Const MR_FOLDER As String = "A13"

Public Sub InstallGenerateMonthlyReportButton()
    Dim ws As Worksheet, b As Button, a As Range
    Set ws = ThisWorkbook.Worksheets("Setting")
    If Len(CStr(ws.Range("A12").Value2)) = 0 Then ws.Range("A12").Value2 = "Monthly report folder"
    If Len(CStr(ws.Range(MR_FOLDER).Value2)) = 0 Then
        ws.Range(MR_FOLDER).Formula = "=""C:\Users\""&$B$5&""\Vanir Global Markets Pte Ltd\Vanir Team - Energy\Data and Models\Report Models_Current\Reports\JW Morning Commentaries"""
    End If
    Set a = ws.Range("D15")
    On Error Resume Next
    ws.Buttons("btnGenerateMonthlyReport").Delete
    On Error GoTo 0
    Set b = ws.Buttons.Add(a.Left, a.Top, 200, 30)
    b.Name = "btnGenerateMonthlyReport"
    b.Caption = "Generate Monthly Report"
    b.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!GenerateMonthlyReport"
    b.Placement = xlFreeFloating
    MsgBox "Report button installed. Check Setting!A13 and save the XLSM.", vbInformation
End Sub

Public Sub GenerateMonthlyReport()
    MRRun True
End Sub

' Recovery: run only after the three existing refresh buttons have succeeded.
Public Sub CloneMonthlyReportOnly()
    MRRun False
End Sub

Private Sub MRRun(ByVal refreshFirst As Boolean)
    Dim st As Worksheet, out As Workbook, wb As Workbook, fs As Object
    Dim firstDay As Date, lastDay As Date, prior As Date, days As Long
    Dim folder As String, srcPath As String, dstPath As String, tempPath As String, stepName As String
    Dim oldEvents As Boolean, oldScreen As Boolean, oldSecurity As Long, oldCalc As XlCalculation
    Dim oldStatus As Variant, changed As Boolean, saved As Boolean, msg As String
    Dim srcRow As Long, dstRow As Long, checks As Collection
    If mReportBuildBusy Then Exit Sub
    mReportBuildBusy = True
    On Error GoTo Failed
    Set st = ThisWorkbook.Worksheets("Setting")
    st.Calculate
    If Not IsDate(st.Range("A3").Value) Then MRFail "Setting!A3 is not a date."
    firstDay = DateSerial(Year(st.Range("A3").Value), Month(st.Range("A3").Value), 1)
    lastDay = DateAdd("d", -1, DateAdd("m", 1, firstDay))
    prior = DateAdd("m", -1, firstDay): days = Day(lastDay)
    If DateValue(st.Range("A3").Value) <> lastDay Or lastDay >= Date Then MRFail "Select a completed month-end in Setting!A2 (A3 must follow)."
    folder = Trim$(CStr(st.Range(MR_FOLDER).Value2))
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Len(folder) = 0 Then MRFail "Set the monthly report folder in Setting!A13."
    If Not fs.FolderExists(folder) Then MRFail "Report folder not found: " & folder
    srcPath = fs.BuildPath(folder, "Report workbook " & MRMonth(prior, True) & ".xlsx")
    dstPath = fs.BuildPath(folder, "Report workbook " & MRMonth(firstDay, True) & ".xlsx")
    If Not fs.FileExists(srcPath) Then MRFail "Previous report not found: " & srcPath
    If fs.FileExists(dstPath) Then MRFail "Output already exists; it will not be overwritten: " & dstPath
    For Each wb In Application.Workbooks
        If StrComp(wb.FullName, srcPath, vbTextCompare) = 0 Then MRFail "Close the previous report before running."
        If StrComp(wb.Name, fs.GetFileName(srcPath), vbTextCompare) = 0 Then MRFail "Close the open workbook named " & wb.Name
        If StrComp(wb.Name, fs.GetFileName(dstPath), vbTextCompare) = 0 Then MRFail "Close the open workbook named " & wb.Name
    Next wb
    srcRow = MRFindMonth(ThisWorkbook.Worksheets("EEX Trading Volumes"), firstDay)
    If MsgBox("Generate " & fs.GetFileName(dstPath) & "?" & vbCrLf & _
        "Previous report: " & fs.GetFileName(srcPath) & vbCrLf & _
        IIf(refreshFirst, "Confirm you are logged in to EEX in your default browser.", _
            "Use existing data ONLY if all three refresh buttons succeeded for this month.") & vbCrLf & _
        "Other market sheets and TOCOM remain from the prior report and require review.", _
        vbOKCancel + vbQuestion) <> vbOK Then GoTo CleanUp

    If refreshFirst Then
        stepName = "Refresh All Queries"
        ReportBuildStageOK = False
        RefreshReportQueries
        If Not ReportBuildStageOK Then MRFail "Refresh was not confirmed successful (or Module1 success hook is missing)."
        ' RefreshAll can report source-specific errors separately; check the existing messages.
        If MsgBox("Confirm all Power Queries refreshed without errors. Continue?", vbYesNo + vbQuestion) <> vbYes Then MRFail "Query refresh not confirmed."
        stepName = "Update Month-End Curves"
        ReportBuildStageOK = False
        UpdateMonthEndCurves
        If Not ReportBuildStageOK Then MRFail "Curve update did not succeed (or Module2 success hook is missing)."
        stepName = "Download & Import EEX"
        ReportBuildStageOK = False
        ImportEEXTradeTape
        If Not ReportBuildStageOK Then MRFail "EEX import failed, was cancelled, or its success hook is missing."
    End If
    stepName = "Validate refreshed source"
    Application.CalculateUntilAsyncQueriesDone
    Application.CalculateFull
    If Not IsDate(st.Range("A3").Value) Then MRFail "Setting date changed."
    If DateValue(st.Range("A3").Value) <> lastDay Then MRFail "Setting date changed during refresh."
    MRValidateSource firstDay, days, srcRow

    stepName = "Open previous report read-only"
    oldEvents = Application.EnableEvents: oldScreen = Application.ScreenUpdating
    oldSecurity = Application.AutomationSecurity: oldCalc = Application.Calculation
    oldStatus = Application.StatusBar: changed = True
    Application.EnableEvents = False: Application.ScreenUpdating = False
    Application.AutomationSecurity = 3: Application.Calculation = xlCalculationManual
    Set out = Workbooks.Open(Filename:=srcPath, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    If out Is ThisWorkbook Then MRFail "Incorrect template workbook."
    If Not out.ReadOnly Then MRFail "Previous report was not opened read-only."
    If out.Date1904 Or ThisWorkbook.Date1904 Then MRFail "This module requires the standard Excel 1900 date system."
    If Not MRMonthMatches(out.Worksheets("TBL_KBL Curves").Range("A3").Value2, prior) Then MRFail "Previous report's first contract is not the expected previous month."
    dstRow = MRFindMonth(out.Worksheets("EEX Trading Volumes"), firstDay)
    Set checks = New Collection
    stepName = "Transfer values without replacing formulas"
    MRTransfer out, firstDay, days, srcRow, dstRow, checks
    stepName = "Apply report formats and restore missing EEX formulas"
    MRRestoreReportLayout out, dstRow
    stepName = "Roll JEPX date headers"
    Application.CalculateFullRebuild
    MRRollDateHeaders out, firstDay, days
    Application.CalculateFull
    stepName = "Validate preserved formulas"
    MRCheckPreserved checks
    stepName = "Validate EEX derived formulas"
    MRValidateEEXDerived out, dstRow
    stepName = "Roll charts"
    MRCharts out, firstDay, days, dstRow
    Application.CalculateFull
    ' Never overwrite a file created while the refresh was running.
    stepName = "Save new report"
    If fs.FileExists(dstPath) Then MRFail "Output appeared during refresh. Nothing was overwritten."
    ' Write a temporary copy, close the unchanged prior file, then move without overwrite.
    tempPath = fs.BuildPath(folder, "~MonthlyReport_" & fs.GetTempName & ".xlsx")
    If fs.FileExists(tempPath) Then MRFail "Temporary path already exists."
    out.SaveCopyAs tempPath
    out.Close SaveChanges:=False
    Set out = Nothing
    If fs.FileExists(dstPath) Then MRFail "Output appeared while saving. Nothing was overwritten."
    fs.MoveFile tempPath, dstPath
    tempPath = vbNullString
    saved = True
    msg = "Created: " & dstPath & vbCrLf & vbCrLf & _
        "Updated: curves, JEPX, daily averages, EEX C:G and related charts." & vbCrLf & _
        "REVIEW before distribution: Brent, TTF, freight, Storage, Coal, USDJPY, TOCOM and older summary formulas were not refreshed." & vbCrLf & _
        "Existing curve change formulas were preserved; missing previous marks may appear as zero-price comparisons."
    GoTo CleanUp
Failed:
    msg = "Report generation stopped" & IIf(Len(stepName) > 0, " at " & stepName, "") & ": " & Err.Description & vbCrLf & _
        "Previous report unchanged. Do not distribute an incomplete report."
CleanUp:
    On Error Resume Next
    If Not out Is Nothing Then
        If Not saved Then out.Close SaveChanges:=False
    End If
    If Len(tempPath) > 0 Then
        If fs.FileExists(tempPath) Then fs.DeleteFile tempPath, True
    End If
    If changed Then
        Application.AutomationSecurity = oldSecurity
        Application.Calculation = oldCalc
        Application.EnableEvents = oldEvents
        Application.ScreenUpdating = oldScreen
        Application.StatusBar = oldStatus
    End If
    ReportBuildStageOK = False: mReportBuildBusy = False
    On Error GoTo 0
    If Len(msg) > 0 Then
        If saved Then MsgBox msg, vbInformation Else MsgBox msg, vbExclamation
    End If
End Sub

Private Function MRMonth(ByVal d As Date, Optional ByVal shortName As Boolean = False) As String
    Dim names As Variant, s As String
    names = Array("January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December")
    s = names(Month(d) - 1)
    If shortName Then s = Left$(s, 3)
    MRMonth = s & " " & Year(d)
End Function

Private Sub MRFail(ByVal msg As String)
    Err.Raise vbObjectError + 1301, "Monthly report", msg
End Sub

Private Function MRMonthMatches(ByVal v As Variant, ByVal d As Date) As Boolean
    Dim t As Date
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then
        If CDbl(v) < 36526 Or CDbl(v) > 73050 Then Exit Function
        t = CDate(CDbl(v))
    ElseIf IsDate(v) Then
        t = CDate(v)
    Else
        Exit Function
    End If
    MRMonthMatches = (Year(t) = Year(d) And Month(t) = Month(d))
End Function

Private Function MRFindMonth(ByVal ws As Worksheet, ByVal d As Date) As Long
    Dim r As Long, hits As Long
    For r = 6 To 65
        If MRMonthMatches(ws.Cells(r, 2).Value2, d) Then
            hits = hits + 1: MRFindMonth = r
        End If
    Next r
    If hits <> 1 Then MRFail "Expected one month in " & ws.Parent.Name & " / " & ws.Name & "!B6:B65. Extend the monthly layout for 2027."
End Function

Private Function MRBlank(ByVal v As Variant) As Boolean
    If IsEmpty(v) Then MRBlank = True: Exit Function
    If VarType(v) = vbString Then MRBlank = (Len(v) = 0)
End Function

Private Sub MRNumeric(ByVal c As Range)
    Dim v As Variant
    v = c.Value2
    If IsError(v) Then MRFail "Excel error: " & c.Parent.Name & "!" & c.Address(False, False)
    If MRBlank(v) Or Not IsNumeric(v) Then MRFail "Missing/non-numeric value: " & c.Parent.Name & "!" & c.Address(False, False)
End Sub

Private Sub MRValidateSource(ByVal d As Date, ByVal days As Long, ByVal rowNum As Long)
    Dim cv As Worksheet, jp As Worksheet, av As Worksheet, tr As Worksheet, ws As Worksheet, q As Worksheet
    Dim r As Long, c As Long, start As Variant, col As Variant, v As Variant, a As Variant
    Set cv = ThisWorkbook.Worksheets("TBL_KBL Curves")
    Set jp = ThisWorkbook.Worksheets("JEPX")
    Set av = ThisWorkbook.Worksheets("JEPX D avg")
    Set tr = ThisWorkbook.Worksheets("EEX Trading Volumes")
    If Not MRMonthMatches(cv.Range("A3").Value2, d) Then MRFail "Curve source is not the selected month."
    If CStr(cv.Range("C2").Value2) <> "End of " & Format$(d, "mmmm yy") Then MRFail "Curve header does not match selected month."
    For r = 3 To 69
        If r <> 56 And r <> 65 Then
            v = cv.Cells(r, 1).Value2
            If IsError(v) Then MRFail "Invalid curve contract label."
            If MRBlank(v) Then MRFail "Missing curve contract at row " & r
            For Each col In Array(3, 11, 19)
                MRNumeric cv.Cells(r, CLng(col))
            Next col
            For Each col In Array(2, 10, 18)
                v = cv.Cells(r, CLng(col)).Value2
                If IsError(v) Then MRFail "Invalid previous curve price at row " & r
                If Not MRBlank(v) Then MRNumeric cv.Cells(r, CLng(col))
            Next col
        End If
    Next r
    For c = 2 To days + 1
        For Each start In Array(1, 53, 105)
            MRNumeric jp.Cells(CLng(start), c)
            If CDbl(jp.Cells(CLng(start), c).Value2) <> CDbl(d) + c - 2 Then MRFail "JEPX date header mismatch."
            For r = CLng(start) + 1 To CLng(start) + 48
                MRNumeric jp.Cells(r, c)
            Next r
        Next start
        MRNumeric av.Cells(1, c)
        If CDbl(av.Cells(1, c).Value2) <> CDbl(d) + c - 2 Then MRFail "Daily average date header mismatch."
        For r = 2 To 10: MRNumeric av.Cells(r, c): Next r
    Next c
    For r = 6 To 14
        For c = 34 To 36: MRNumeric av.Cells(r, c): Next c
    Next r
    For c = 3 To 5: MRNumeric tr.Cells(rowNum, c): Next c
    If tr.Cells(rowNum, 3).Value2 <= 0 Or tr.Cells(rowNum, 4).Value2 < 0 Or tr.Cells(rowNum, 5).Value2 < 0 Then MRFail "Invalid EEX monthly volumes."
    If tr.Cells(rowNum, 3).Value2 <= tr.Cells(rowNum, 5).Value2 Then MRFail "Total EEX volume must exceed bilateral volume."
    Set ws = ThisWorkbook.Worksheets("Convert")
    If Not MRMonthMatches(ws.Range("AL2").Value2, d) Then MRFail "TradeTape conversion is not the selected month."
    MRNumeric ws.Range("AT2")
    If Abs(CDbl(ws.Range("AT2").Value2) - CDbl(tr.Cells(rowNum, 3).Value2)) > 0.01 Then MRFail "TradeTape total does not match report column C."
    Set q = ThisWorkbook.Worksheets("Mkt Share")
    If Not MRMonthMatches(q.Range("A2").Value2, d) Then MRFail "Market Share query is not the selected month."
    MRNumeric q.Range("B2"): MRNumeric q.Range("C2")
    If Abs(CDbl(q.Range("B2").Value2) - CDbl(tr.Cells(rowNum, 4).Value2)) > 0.01 Or _
       Abs(CDbl(q.Range("C2").Value2) - CDbl(tr.Cells(rowNum, 5).Value2)) > 0.01 Then MRFail "Market Share query totals do not match report D:E."
End Sub

' Value transfer routine. Formula, array, and spill cells are never overwritten here.
' If a formula is skipped, its calculated value must match the source after calculation.
Private Sub MRPut(ByVal dest As Range, ByVal v As Variant, ByVal checks As Collection)
    Dim isProtected As Boolean, spill As Variant, item As Collection
    If IsError(v) Then MRFail "Cannot copy Excel error to " & dest.Parent.Name & "!" & dest.Address(False, False)
    isProtected = dest.HasFormula Or dest.HasArray
    spill = dest.HasSpill
    If Not IsNull(spill) Then
        If CBool(spill) Then isProtected = True
    End If
    If isProtected Then
        Set item = New Collection
        item.Add dest
        item.Add v
        checks.Add item
        Exit Sub
    End If
    If dest.MergeCells Then
        If dest.Address <> dest.MergeArea.Cells(1, 1).Address Then MRFail "Unexpected merged cell: " & dest.Address
    End If
    If MRBlank(v) Then
        dest.ClearContents
    Else
        ' Strings beginning with '=' must remain literal values, not formulas.
        If VarType(v) = vbString Then
            If Left$(CStr(v), 1) = "=" Then MRFail "Unexpected formula-like text in source."
        End If
        dest.Value2 = v
    End If
End Sub

Private Sub MRCheckPreserved(ByVal checks As Collection)
    Dim item As Collection, c As Range, v As Variant, expected As Variant, equal As Boolean
    For Each item In checks
        Set c = item(1): expected = item(2): v = c.Value2: equal = False
        If Not IsError(v) Then
            If MRBlank(v) And MRBlank(expected) Then
                equal = True
            ElseIf Not MRBlank(v) And Not MRBlank(expected) Then
                If IsNumeric(v) And IsNumeric(expected) Then
                    equal = (Abs(CDbl(v) - CDbl(expected)) < 0.000001)
                Else
                    equal = (CStr(v) = CStr(expected))
                End If
            End If
        End If
        If Not equal Then MRFail "Preserved formula does not match refreshed data: " & c.Parent.Name & "!" & c.Address(False, False) & ". Review template; no report saved."
    Next item
End Sub

Private Sub MRTransfer(ByVal out As Workbook, ByVal d As Date, ByVal days As Long, ByVal srcRow As Long, ByVal dstRow As Long, ByVal checks As Collection)
    Dim a As Worksheet, b As Worksheet, col As Variant, start As Variant
    Dim r As Long, c As Long, v As Variant
    Set a = ThisWorkbook.Worksheets("TBL_KBL Curves"): Set b = out.Worksheets(a.Name)
    For Each col In Array(2, 3, 10, 11, 18, 19)
        MRPut b.Cells(2, CLng(col)), a.Cells(2, CLng(col)).Value2, checks
    Next col
    For r = 3 To 69
        If r <> 56 And r <> 65 Then
            For Each col In Array(1, 2, 3, 9, 10, 11, 17, 18, 19)
                MRPut b.Cells(r, CLng(col)), a.Cells(r, CLng(col)).Value2, checks
            Next col
        End If
    Next r
    ' Existing date header formulas are not written. Only the 48 x 31 input blocks.
    Set a = ThisWorkbook.Worksheets("JEPX"): Set b = out.Worksheets(a.Name)
    For Each start In Array(2, 54, 106)
        For r = CLng(start) To CLng(start) + 47
            For c = 2 To 32
                v = Empty
                If c <= days + 1 Then v = a.Cells(r, c).Value2
                MRPut b.Cells(r, c), v, checks
            Next c
        Next r
    Next start
    Set a = ThisWorkbook.Worksheets("JEPX D avg"): Set b = out.Worksheets(a.Name)
    For r = 2 To 10
        For c = 2 To 32
            v = Empty
            If c <= days + 1 Then v = a.Cells(r, c).Value2
            MRPut b.Cells(r, c), v, checks
        Next c
    Next r
    MRPut b.Range("AG4"), a.Range("AG4").Value2, checks
    For r = 6 To 14
        For c = 34 To 36
            MRPut b.Cells(r, c), a.Cells(r, c).Value2, checks
        Next c
    Next r
    Set a = ThisWorkbook.Worksheets("EEX Trading Volumes"): Set b = out.Worksheets(a.Name)
    For c = 3 To 5
        MRPut b.Cells(dstRow, c), a.Cells(srcRow, c).Value2, checks
    Next c
End Sub



' V3: fix only the specified curve number formats and current-month EEX derived cells.
' No copying of styles from the automation workbook; all other template styles remain.
Private Sub MRRestoreReportLayout(ByVal out As Workbook, ByVal dstRow As Long)
    Dim ws As Worksheet, c As Range, block As Variant, section As Variant, bounds As Variant
    Dim accounting As String, wholeAccounting As String
    ' Exact symbol-free Accounting, 2 decimals, from the approved November template.
    accounting = "_-* #,##0.00_-;\-* #,##0.00_-;_-* ""-""??_-;_-@_-"
    Set ws = out.Worksheets("TBL_KBL Curves")
    For Each block In Array(4, 12, 20)
        For Each section In Array("3:55", "57:64", "66:69")
            bounds = Split(CStr(section), ":")
            ws.Range(ws.Cells(CLng(bounds(0)), CLng(block)), _
                     ws.Cells(CLng(bounds(1)), CLng(block) + 2)).NumberFormat = accounting
        Next section
    Next block

    Set ws = out.Worksheets("EEX Trading Volumes")
    ' F and G are derived, never imported from the source workbook. If the template
    ' has a formula, including an array/spill formula, do not replace it.
    Set c = ws.Cells(dstRow, 6)
    If Not MRHeaderProtected(c) Then
        If c.MergeCells Then MRFail "Unexpected merged EEX formula cell: " & c.Address(False, False)
        c.FormulaR1C1 = "=RC[-3]-RC[-1]"
    End If
    wholeAccounting = "_(* #,##0_);_(* \(#,##0\);_(* ""-""??_);_(@_)"
    c.NumberFormat = wholeAccounting
    Set c = ws.Cells(dstRow, 7)
    If Not MRHeaderProtected(c) Then
        If c.MergeCells Then MRFail "Unexpected merged EEX formula cell: " & c.Address(False, False)
        c.FormulaR1C1 = "=IFERROR(RC[-3]/RC[-1],"""")"
    End If
End Sub

' Recalculate before saving and verify both derived results against the local C:E.
' Existing incompatible formulas are reported, not silently replaced.
Private Sub MRValidateEEXDerived(ByVal out As Workbook, ByVal dstRow As Long)
    Dim ws As Worksheet, expectedF As Double, expectedG As Double
    Set ws = out.Worksheets("EEX Trading Volumes")
    MRNumeric ws.Cells(dstRow, 3)
    MRNumeric ws.Cells(dstRow, 4)
    MRNumeric ws.Cells(dstRow, 5)
    MRNumeric ws.Cells(dstRow, 6)
    MRNumeric ws.Cells(dstRow, 7)
    expectedF = CDbl(ws.Cells(dstRow, 3).Value2) - CDbl(ws.Cells(dstRow, 5).Value2)
    If expectedF <= 0 Then MRFail "EEX excluding bilateral volume must be positive."
    expectedG = CDbl(ws.Cells(dstRow, 4).Value2) / expectedF
    If Abs(CDbl(ws.Cells(dstRow, 6).Value2) - expectedF) > 0.01 Then _
        MRFail "Existing EEX formula does not equal C-E at F" & dstRow & ". Review template."
    If Abs(CDbl(ws.Cells(dstRow, 7).Value2) - expectedG) > 0.000001 Then _
        MRFail "Existing EEX market share formula does not equal D/F at G" & dstRow & ". Review template."
End Sub

' Preserve the existing formulas if they roll correctly. Only the four known
' JEPX date-header blocks may be repaired, and replacing a formula requires
' explicit approval. The original report is opened read-only throughout.
Private Sub MRRollDateHeaders(ByVal out As Workbook, ByVal d As Date, ByVal days As Long)
    Dim ws As Worksheet, rr As Variant
    Set ws = out.Worksheets("JEPX")
    For Each rr In Array(1, 53, 105)
        MRRollOneHeader ws, CLng(rr), d, days
    Next rr
    Set ws = out.Worksheets("JEPX D avg")
    MRRollOneHeader ws, 1, d, days
End Sub

Private Function MRHeaderProtected(ByVal c As Range) As Boolean
    MRHeaderProtected = c.HasFormula Or c.HasArray
    If c.HasSpill Then MRHeaderProtected = True
End Function

Private Function MRHeaderCellOK(ByVal c As Range, ByVal d As Date, ByVal dayIndex As Long, ByVal days As Long) As Boolean
    Dim v As Variant
    v = c.Value2
    If IsError(v) Then Exit Function
    If dayIndex <= days Then
        If IsNumeric(v) And Not MRBlank(v) Then
            MRHeaderCellOK = (CDbl(v) = CDbl(d) + dayIndex - 1)
        End If
    Else
        If MRBlank(v) Then
            MRHeaderCellOK = True
        ElseIf IsNumeric(v) Then
            ' Older linked date headers may return 0 outside the month.
            MRHeaderCellOK = (CDbl(v) = 0)
        End If
    End If
End Function

Private Function MRBadHeader(ByVal block As Range, ByVal d As Date, ByVal days As Long) As String
    Dim c As Range, i As Long
    For Each c In block.Cells
        i = i + 1
        If Not MRHeaderCellOK(c, d, i, days) Then
            MRBadHeader = c.Parent.Name & "!" & c.Address(False, False) & _
                " (found: " & c.Text & "; expected: "
            If i <= days Then
                MRBadHeader = MRBadHeader & Format$(DateAdd("d", i - 1, d), "dd-mmm-yyyy") & ")"
            Else
                MRBadHeader = MRBadHeader & "blank outside selected month)"
            End If
            Exit Function
        End If
    Next c
End Function

Private Sub MRRollOneHeader(ByVal ws As Worksheet, ByVal rr As Long, ByVal d As Date, ByVal days As Long)
    Dim block As Range, c As Range, ar As Range, parent As Range, inside As Range
    Dim v As Variant, seq As Boolean, bad As String, i As Long
    Set block = ws.Range(ws.Cells(rr, 2), ws.Cells(rr, 32))
    ws.Calculate
    bad = MRBadHeader(block, d, days)
    If Len(bad) = 0 Then Exit Sub

    ' If the first cell is a SEQUENCE formula, do not fill its spill area with
    ' constants. Clear stale date constants only, to unblock an expanding spill.
    If block.Cells(1, 1).HasFormula Then
        seq = (InStr(1, CStr(block.Cells(1, 1).Formula2), "SEQUENCE(", vbTextCompare) > 0)
    End If
    For Each c In block.Cells
        i = i + 1
        If Not MRHeaderProtected(c) Then
            v = c.Value2
            If IsError(v) Then MRFail "Unexpected constant error in date header: " & ws.Name & "!" & c.Address(False, False)
            If Not MRBlank(v) Then
                If Not IsDate(v) Then
                    If Not IsNumeric(v) Then MRFail "Unexpected non-date content in " & ws.Name & "!" & c.Address(False, False)
                    If CDbl(v) <> 0 And (CDbl(v) < 36526 Or CDbl(v) > 73050) Then MRFail "Unexpected non-date number in " & ws.Name & "!" & c.Address(False, False)
                End If
            End If
            If seq Then
                If i > 1 And Not MRBlank(v) Then c.ClearContents
            ElseIf Not MRHeaderCellOK(c, d, i, days) Then
                If i <= days Then
                    If rr = 53 Or rr = 105 Then
                        c.Formula = "=" & ws.Cells(1, c.Column).Address(False, False)
                    Else
                        c.Value2 = CDbl(d) + i - 1
                    End If
                Else
                    c.ClearContents
                End If
            End If
        End If
    Next c
    Application.CalculateFullRebuild
    bad = MRBadHeader(block, d, days)
    If Len(bad) = 0 Then Exit Sub

    ' Still wrong: the template formula itself is incompatible. Do not silently
    ' overwrite it. Ask before repairing this date-header row only.
    If MsgBox("The cloned report has an incompatible date header:" & vbCrLf & bad & vbCrLf & vbCrLf & _
        "Repair ONLY " & ws.Name & "!" & block.Address(False, False) & _
        " with a date formula linked to TBL_KBL Curves!A3?" & vbCrLf & _
        "All price, volume and other formulas will be preserved. The previous report will remain unchanged.", _
        vbYesNo + vbExclamation + vbDefaultButton2, "Repair report date header") <> vbYes Then
        MRFail "Date-header repair declined: " & bad
    End If

    ' Verify that any array/spill is fully contained in this header before clearing.
    For Each c In block.Cells
        Set ar = Nothing
        If c.HasSpill Then
            Set parent = c.SpillParent
            Set ar = parent.SpillingToRange
        ElseIf c.HasArray Then
            Set ar = c.CurrentArray
        End If
        If Not ar Is Nothing Then
            Set inside = Application.Intersect(ar, block)
            If inside Is Nothing Then MRFail "Date array outside header: " & ws.Name
            If inside.Cells.CountLarge <> ar.Cells.CountLarge Then MRFail "Date array extends outside header: " & ws.Name
        End If
        If c.MergeCells Then MRFail "Unexpected merged date header: " & ws.Name & "!" & c.Address(False, False)
    Next c
    For Each c In block.Cells
        If c.HasSpill Then
            Set parent = c.SpillParent
            parent.ClearContents
        ElseIf c.HasArray Then
            c.CurrentArray.ClearContents
        End If
    Next c
    block.ClearContents
    block.Cells(1, 1).Formula2 = "=SEQUENCE(1,DAY(EOMONTH('TBL_KBL Curves'!$A$3,0)),EOMONTH('TBL_KBL Curves'!$A$3,-1)+1,1)"
    Application.CalculateFullRebuild
    bad = MRBadHeader(block, d, days)
    If Len(bad) > 0 Then MRFail "Date-header repair did not validate: " & bad
End Sub

Private Sub MRCharts(ByVal out As Workbook, ByVal d As Date, ByVal days As Long, ByVal dstRow As Long)
    Dim ws As Worksheet, co As ChartObject, ch As Chart, se As Series
    Dim start As Long, c As Long, r As Long, hits As Long, title As String, region As String
    Dim seen As Object
    Set seen = CreateObject("Scripting.Dictionary")
    Set ws = out.Worksheets("JEPX")
    For Each co In ws.ChartObjects
        Set ch = co.Chart
        If ch.HasTitle Then
            title = ch.ChartTitle.Text: start = 0
            If InStr(1, title, "Tokyo JEPX Trading Period Prices", vbTextCompare) > 0 Then start = 2: region = "Tokyo"
            If InStr(1, title, "Kansai JEPX Trading Period Prices", vbTextCompare) > 0 Then start = 54: region = "Kansai"
            If InStr(1, title, "Chubu JEPX Trading Period Prices", vbTextCompare) > 0 Then start = 106: region = "Chubu"
            If start > 0 Then
                If seen.Exists(region) Then MRFail "Duplicate JEPX chart for " & region
                seen.Add region, True
                Do While ch.SeriesCollection.Count > days
                    ch.SeriesCollection(ch.SeriesCollection.Count).Delete
                Loop
                Do While ch.SeriesCollection.Count < days
                    Set se = ch.SeriesCollection.NewSeries
                Loop
                For c = 2 To days + 1
                    MRNumeric ws.Cells(1, c)
                    If CDbl(ws.Cells(1, c).Value2) <> CDbl(d) + c - 2 Then MRFail "Template date formula mismatch: " & ws.Name & "!" & ws.Cells(1, c).Address(False, False)
                    Set se = ch.SeriesCollection(c - 1)
                    se.Name = "='JEPX'!" & ws.Cells(1, c).Address
                    se.XValues = ws.Range(ws.Cells(start, 1), ws.Cells(start + 47, 1))
                    se.Values = ws.Range(ws.Cells(start, c), ws.Cells(start + 47, c))
                Next c
                ch.ChartTitle.Text = region & " JEPX Trading Period Prices: " & MRMonth(d)
                ch.DisplayBlanksAs = xlNotPlotted
            End If
        End If
    Next co
    If seen.Count <> 3 Then MRFail "Expected 3 regional JEPX charts in template."
    Set ws = out.Worksheets("JEPX D avg"): hits = 0
    For Each co In ws.ChartObjects
        Set ch = co.Chart
        If ch.HasTitle Then
            If InStr(1, ch.ChartTitle.Text, "JEPX Daily Average Prices", vbTextCompare) > 0 Then
                hits = hits + 1
                If ch.SeriesCollection.Count <> 9 Then MRFail "Expected 9 daily average series."
                For c = 2 To days + 1
                    MRNumeric ws.Cells(1, c)
                    If CDbl(ws.Cells(1, c).Value2) <> CDbl(d) + c - 2 Then MRFail "Template daily average date mismatch: " & ws.Name & "!" & ws.Cells(1, c).Address(False, False)
                Next c
                For r = 2 To 10
                    Set se = ch.SeriesCollection(r - 1)
                    se.XValues = ws.Range(ws.Cells(1, 2), ws.Cells(1, days + 1))
                    se.Values = ws.Range(ws.Cells(r, 2), ws.Cells(r, days + 1))
                Next r
                ch.ChartTitle.Text = "JEPX Daily Average Prices: " & MRMonth(d)
                ch.DisplayBlanksAs = xlNotPlotted
            End If
        End If
    Next co
    If hits <> 1 Then MRFail "Expected one JEPX daily average chart."
    Set ws = out.Worksheets("EEX Trading Volumes"): hits = 0
    For Each co In ws.ChartObjects
        Set ch = co.Chart
        If ch.HasTitle Then
            If InStr(1, ch.ChartTitle.Text, "Japan Electricity Futures, Monthly Traded Volume", vbTextCompare) > 0 Then
                hits = hits + 1
                If ch.SeriesCollection.Count <> 2 Or dstRow < 18 Then MRFail "Monthly EEX chart layout changed."
                Set se = ch.SeriesCollection(1)
                se.XValues = ws.Range("B18:B" & dstRow): se.Values = ws.Range("C18:C" & dstRow)
                Set se = ch.SeriesCollection(2)
                se.XValues = ws.Range("B18:B" & dstRow): se.Values = ws.Range("J18:J" & dstRow)
                ch.DisplayBlanksAs = xlNotPlotted
            End If
        End If
    Next co
    If hits <> 1 Then MRFail "Expected one monthly EEX volume chart."
End Sub
