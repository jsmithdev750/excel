Option Explicit

' V2: REPLACE the previous Month_End_Curve_Update module only.
' Fixed 65-contract report layout, verified against Report workbook Nov 2026.xlsx.
' Restore original chart ranges if V1 expanded them. Keep JEPX VBA unchanged.
' InstallMonthEndCurveButton once, then use UpdateMonthEndCurves from Setting.
' Reads full-format EOD workbooks only; never saves or refreshes source files.
Private Const MC_PREFIX As String = "Vanir EEX Japan Power Curve_"
Private Const MC_ROOT As String = "\Vanir Global Markets Pte Ltd\Vanir Team - Energy\Data and Models\Report Models_Current\Vanir EEX JPN Curves"
Private mcBusy As Boolean

Public Sub InstallMonthEndCurveButton()
    Dim ws As Worksheet, b As Button, a As Range
    Set ws = ThisWorkbook.Worksheets("Setting")
    Set a = ws.Range("D5")
    On Error Resume Next
    ws.Buttons("btnMonthEndCurves").Delete
    On Error GoTo 0
    Set b = ws.Buttons.Add(a.Left, a.Top, 160, 30)
    With b
        .Name = "btnMonthEndCurves"
        .Caption = "Update Month-End Curves"
        .OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!UpdateMonthEndCurves"
        .Placement = xlFreeFloating
    End With
    MsgBox "Curve button installed. Save your report as XLSM.", vbInformation
End Sub

Public Sub UpdateMonthEndCurves()
    Dim st As Worksheet, dest As Worksheet, root As String, usr As String
    Dim selectedDate As Date, prevEnd As Date, curDate As Date, prevDate As Date
    Dim curPath As String, prevPath As String, a As Variant, p As Variant
    Dim d As Object, seen As Object, r As Long, outRow As Long, k As String, j As Long
    Dim pair As Variant, prior As Variant, missing As Long, expanded As Boolean
    Dim counts(1 To 4) As Long, limits As Variant, starts As Variant, group As Long
    Dim out(1 To 67, 1 To 3) As Variant, outK(1 To 67, 1 To 3) As Variant
    Dim outC(1 To 67, 1 To 3) As Variant
    Dim co As ChartObject, s As Series, plans As Collection, seriesList As Collection
    Dim newF As String, i As Long, oldCalc As XlCalculation, oldScreen As Boolean
    Dim oldEvents As Boolean, oldSec As Long, oldStatus As Variant, msg As String, Failed As Boolean
    If mcBusy Then Exit Sub
    mcBusy = True
    oldCalc = Application.Calculation: oldScreen = Application.ScreenUpdating
    oldEvents = Application.EnableEvents: oldSec = Application.AutomationSecurity
    oldStatus = Application.StatusBar
    On Error GoTo Failed
    Set st = ThisWorkbook.Worksheets("Setting")
    Set dest = ThisWorkbook.Worksheets("TBL_KBL Curves")
    st.Calculate
    If Not IsDate(st.Range("A3").Value) Then Err.Raise vbObjectError + 201, , "Setting!A3 must be a valid date."
    selectedDate = DateValue(st.Range("A3").Value)
    prevEnd = DateSerial(Year(selectedDate), Month(selectedDate), 0)
    usr = Trim$(CStr(st.Range("B5").Value2))
    If Len(usr) = 0 Then Err.Raise vbObjectError + 202, , "Enter your Windows username in Setting!B5."
    root = "C:\Users\" & usr & MC_ROOT
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.AutomationSecurity = 3 ' msoAutomationSecurityForceDisable
    Application.StatusBar = "Finding month-end EOD curve files..."
    curPath = MCFind(root, selectedDate, curDate)
    prevPath = MCFind(root, prevEnd, prevDate)
    Application.StatusBar = "Reading current and previous EOD files..."
    a = MCRead(curPath): p = MCRead(prevPath)
    Set d = CreateObject("Scripting.Dictionary")
    Set seen = CreateObject("Scripting.Dictionary")
    ' B:X/Y read: B=1, C=2, M=12, N=13, X=23, Y=24.
    For r = 1 To UBound(p, 1)
        k = MCKey(p(r, 1))
        If Len(k) > 0 Then
            MCCheckRegionLabels p, r, k, prevPath
            If d.Exists(k) Then Err.Raise vbObjectError + 203, , "Duplicate previous contract: " & k
            d.Add k, Array(MCPrice(p(r, 2)), MCPrice(p(r, 24)), MCPrice(p(r, 13)))
        End If
    Next r
    If d.count = 0 Then Err.Raise vbObjectError + 204, , "No previous contracts found."
    limits = Array(36, 17, 8, 4)
    starts = Array(3, 39, 57, 66)
    For r = 1 To UBound(a, 1)
        k = MCKey(a(r, 1))
        If Len(k) = 0 Then GoTo WrongLayout
        If seen.Exists(k) Then Err.Raise vbObjectError + 206, , "Duplicate current contract: " & k
        seen.Add k, True
        MCCheckRegionLabels a, r, k, curPath
        Select Case Left$(k, 1)
            Case "M": group = 1
            Case "Q": group = 2
            Case "S", "W": group = 3
            Case "F": group = 4
            Case Else: GoTo WrongLayout
        End Select
        counts(group) = counts(group) + 1
        If counts(group) <= limits(group - 1) Then
            outRow = starts(group - 1) - 3 + counts(group)
            out(outRow, 1) = a(r, 1)
            outK(outRow, 1) = a(r, 1)
            outC(outRow, 1) = a(r, 1)
            pair = Array(MCPrice(a(r, 2)), MCPrice(a(r, 24)), MCPrice(a(r, 13)))
            out(outRow, 3) = pair(0): outK(outRow, 3) = pair(1): outC(outRow, 3) = pair(2)
            If d.Exists(k) Then
                prior = d(k)
                out(outRow, 2) = prior(0): outK(outRow, 2) = prior(1): outC(outRow, 2) = prior(2)
            Else
                missing = missing + 1
            End If
        End If
    Next r
    For group = 1 To 4
        If counts(group) < limits(group - 1) Then GoTo WrongLayout
    Next group
    If MCKey(out(1, 1)) <> ("M" & Format$(selectedDate, "yyyymm")) Then
        Err.Raise vbObjectError + 217, , "First source month does not match Setting!A3. Report not changed."
    End If
    For r = 1 To 36
        If MCKey(out(r, 1)) <> ("M" & Format$(DateAdd("m", r - 1, selectedDate), "yyyymm")) Then GoTo WrongLayout
    Next r
    ' Check all chart ranges before changing report cells.
    Set plans = New Collection: Set seriesList = New Collection
    For Each co In dest.ChartObjects
        For Each s In co.Chart.SeriesCollection
            newF = MCChartFormula(s.Formula)
            If newF <> "" Then
                plans.Add newF: seriesList.Add s
            End If
        Next s
    Next co
    If plans.count <> 48 Then Err.Raise vbObjectError + 207, , "Expected 48 chart series (24 charts). Report not changed; check chart layout."
    If Left$(MCKey(dest.Range("A39").Value2), 1) <> "Q" And _
       Left$(MCKey(dest.Range("A41").Value2), 1) <> "Q" Then
        Err.Raise vbObjectError + 208, , "Unexpected report layout. Report not changed."
    End If
    expanded = (Left$(MCKey(dest.Range("A41").Value2), 1) = "Q" And Left$(MCKey(dest.Range("A39").Value2), 1) = "M")
    Application.StatusBar = "Updating 65 contracts and restoring original chart ranges..."
    dest.Range("A3:C69").Value2 = out
    dest.Range("I3:K69").Value2 = outK
    dest.Range("Q3:S69").Value2 = outC
    ' Remove extra cells left by the previous expanded version only.
    If expanded Then dest.Range("A70:F72,I70:N72,Q70:V72").ClearContents
    ' Use the selected month in headers; actual source dates are shown in completion message.
    dest.Range("B2").Value = "End of " & Format$(prevEnd, "mmmm yy")
    dest.Range("C2").Value = "End of " & Format$(selectedDate, "mmmm yy")
    dest.Range("J2").Formula = "=B2": dest.Range("K2").Formula = "=C2"
    dest.Range("R2").Formula = "=B2": dest.Range("S2").Formula = "=C2"
    For r = 3 To 69
        If r <> 56 And r <> 65 Then
            dest.Cells(r, 9).Formula = "=A" & r
            dest.Cells(r, 17).Formula = "=A" & r
        End If
    Next r
    For j = 1 To 17 Step 8
        dest.Range(dest.Cells(3, j), dest.Cells(38, j)).NumberFormat = "mmm-yy"
        dest.Range(dest.Cells(39, j), dest.Cells(69, j)).NumberFormat = "General"
        dest.Range(dest.Cells(3, j + 3), dest.Cells(69, j + 3)).FormulaR1C1 = "=IF(COUNT(RC[-2]:RC[-1])=2,RC[-1]-RC[-2],"""")"
        dest.Range(dest.Cells(3, j + 4), dest.Cells(69, j + 4)).FormulaR1C1 = "=IF(ISNUMBER(RC[-1]),IF(RC[-1]>0,RC[-1],""""),"""")"
        dest.Range(dest.Cells(3, j + 5), dest.Cells(69, j + 5)).FormulaR1C1 = "=IF(ISNUMBER(RC[-2]),IF(RC[-2]<0,RC[-2],""""),"""")"
        dest.Range(dest.Cells(56, j + 3), dest.Cells(56, j + 5)).ClearContents
        dest.Range(dest.Cells(65, j + 3), dest.Cells(65, j + 5)).ClearContents
    Next j
    For i = 1 To plans.count
        Set s = seriesList(i)
        If s.Formula <> plans(i) Then s.Formula = plans(i)
    Next i
    For Each co In dest.ChartObjects
        co.Chart.DisplayBlanksAs = xlNotPlotted
    Next co
    dest.Calculate
    msg = "Month-end curves updated (65 contracts)." & vbCrLf & vbCrLf & _
          "Previous: " & Format$(prevDate, "dd mmm yyyy") & vbCrLf & prevPath & vbCrLf & vbCrLf & _
          "Current: " & Format$(curDate, "dd mmm yyyy") & vbCrLf & curPath
    If missing > 0 Then msg = msg & vbCrLf & vbCrLf & missing & " contract(s) absent from previous file; previous prices and changes left blank."
    If selectedDate < DateSerial(Year(selectedDate), Month(selectedDate) + 1, 0) Then msg = msg & vbCrLf & vbCrLf & "Selected month is not yet at month-end. Current prices are as of the available date above."
    GoTo Cleanup
WrongLayout:
    Err.Raise vbObjectError + 209, , "Unexpected source contract layout. Need at least 36 monthly, 17 quarterly, 8 seasonal and 4 fiscal-year contracts. Report not changed."
Failed:
    Failed = True
    msg = "Curve update stopped: " & Err.Description & vbCrLf & "Check source files and report before using the charts."
Cleanup:
    On Error Resume Next
    Application.CutCopyMode = False
    Application.AutomationSecurity = oldSec
    Application.Calculation = oldCalc
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen
    Application.StatusBar = oldStatus
    mcBusy = False
    On Error GoTo 0
    If Not Failed Then ReportBuildStageOK = True
    If Failed Then MsgBox msg, vbExclamation Else MsgBox msg, vbInformation
End Sub

Private Function MCFind(ByVal root As String, ByVal cutoff As Date, ByRef foundDate As Date) As String
    Dim fs As Object, yr As String, mo As String, best As String
    Set fs = CreateObject("Scripting.FileSystemObject")
    yr = root & "\Vanir JPN Curve Archive " & Format$(cutoff, "yyyy")
    mo = yr & "\" & Format$(cutoff, "mmyyyy")
    If Not fs.FolderExists(yr) Then Err.Raise vbObjectError + 210, , "Archive folder not found: " & yr
    foundDate = 0
    ' Search monthly folder first: it wins ties against loose files.
    If fs.FolderExists(mo) Then MCScan fs, mo, cutoff, foundDate, best
    MCScan fs, yr, cutoff, foundDate, best
    If Len(best) = 0 Then Err.Raise vbObjectError + 211, , "No full-format EOD file for " & Format$(cutoff, "mmmm yyyy") & " on or before " & Format$(cutoff, "dd mmm yyyy") & ". Searched: " & mo & " and " & yr
    MCFind = best
End Function

Private Sub MCScan(ByVal fs As Object, ByVal folder As String, ByVal cutoff As Date, ByRef bestDate As Date, ByRef best As String)
    Dim f As Object, re As Object, m As Object, dt As Date, yy As Long, mm As Long, dd As Long
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = True
    re.Pattern = "^Vanir EEX Japan Power Curve_(\d{2})\.(\d{2})\.(\d{2})\.xlsx$"
    For Each f In fs.GetFolder(folder).Files
        If re.Test(f.Name) Then
            Set m = re.Execute(f.Name)(0)
            yy = 2000 + CLng(m.SubMatches(0)): mm = CLng(m.SubMatches(1)): dd = CLng(m.SubMatches(2))
            dt = DateSerial(yy, mm, dd)
            If Year(dt) = yy And Month(dt) = mm And Day(dt) = dd Then
                If Year(dt) = Year(cutoff) And Month(dt) = Month(cutoff) And dt <= cutoff Then
                    If dt > bestDate Then bestDate = dt: best = f.path
                End If
            End If
        End If
    Next f
End Sub

Private Function MCRead(ByVal path As String) As Variant
    Dim wb As Workbook, x As Workbook, ws As Worksheet, opened As Boolean
    Dim e As Long, msg As String
    On Error GoTo Failed
    For Each x In Application.Workbooks
        If StrComp(x.FullName, path, vbTextCompare) = 0 Then Set wb = x: Exit For
    Next x
    If wb Is Nothing Then
        Set wb = Workbooks.Open(fileName:=path, UpdateLinks:=0, ReadOnly:=True, IgnoreReadOnlyRecommended:=True, AddToMru:=False, Notify:=False)
        opened = True
    ElseIf Not wb.Saved Then
        Err.Raise vbObjectError + 212, , "Save or close the open source workbook first: " & path
    End If
    If wb.Date1904 Then Err.Raise vbObjectError + 213, , "Unexpected 1904 date system: " & path
    Set ws = wb.Worksheets(1)
    If UCase$(ws.Name) <> "CURVE" Then Err.Raise vbObjectError + 214, , "First worksheet is not CURVE: " & path
    If UCase$(Trim$(CStr(ws.Range("C19").Value2))) <> "TBL" Or _
       UCase$(Trim$(CStr(ws.Range("N19").Value2))) <> "CBL" Or _
       UCase$(Trim$(CStr(ws.Range("Y19").Value2))) <> "KBL" Then Err.Raise vbObjectError + 215, , "Curve region headers changed: " & path
    MCRead = ws.Range("B20:Y87").Value2
    If opened Then wb.Close SaveChanges:=False
    Exit Function
Failed:
    e = Err.Number: msg = Err.Description
    On Error Resume Next
    If opened Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Err.Raise e, , msg
End Function

Private Function MCKey(ByVal v As Variant) As String
    Dim dt As Date, t As String, re As Object
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then
        If CDbl(v) >= 36526 And CDbl(v) <= 73415 Then
            dt = CDate(CDbl(v))
            MCKey = "M" & Format$(dt, "yyyymm")
        End If
        Exit Function
    End If
    t = UCase$(Replace(Replace(Trim$(CStr(v)), "-", ""), " ", ""))
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "^(Q[1-4]|SUM|WIN|FY)(20)?[0-9]{2}$"
    If re.Test(t) Then
        If Left$(t, 1) = "Q" Or Left$(t, 2) = "FY" Then
            MCKey = Left$(t, 2) & Right$(t, 2)
        Else
            MCKey = Left$(t, 3) & Right$(t, 2)
        End If
    End If
End Function

Private Sub MCCheckRegionLabels(ByRef data As Variant, ByVal r As Long, ByVal k As String, ByVal path As String)
    If MCKey(data(r, 12)) <> k Or MCKey(data(r, 23)) <> k Then Err.Raise vbObjectError + 216, , "Regional contract labels do not align at CURVE row " & (r + 19) & " in " & path
End Sub

Private Function MCPrice(ByVal v As Variant) As Variant
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then
        If Len(Trim$(CStr(v))) = 0 Then Exit Function
    End If
    If IsNumeric(v) Then MCPrice = CDbl(v)
End Function

Private Function MCChartFormula(ByVal f As String) As String
    Dim re As Object, matches As Object, m As Object, first As Long, last As Long
    Dim newFirst As Long, newLast As Long, result As String, i As Long
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.Pattern = "(\$[A-Z]+\$)([0-9]+):(\$[A-Z]+\$)([0-9]+)"
    Set matches = re.Execute(f)
    If matches.count <> 2 Then Exit Function
    result = f
    For i = matches.count - 1 To 0 Step -1
        Set m = matches(i)
        first = CLng(m.SubMatches(1)): last = CLng(m.SubMatches(3))
        Select Case first
            Case 3: newFirst = 3: newLast = 38
            Case 39, 41: newFirst = 39: newLast = 56
            Case 57, 59: newFirst = 57: newLast = 65
            Case 66, 68: newFirst = 66: newLast = 69
            Case Else: Exit Function
        End Select
        result = Left$(result, m.FirstIndex) & m.SubMatches(0) & newFirst & ":" & m.SubMatches(2) & newLast & Mid$(result, m.FirstIndex + m.Length + 1)
    Next i
    MCChartFormula = result
End Function

