Attribute VB_Name = "modEEXTradeTape"
Option Explicit

' Windows desktop Excel (32-bit or 64-bit, VBA7).
' Open the verified GET endpoint in the DEFAULT browser. Never read cookies.
Private Declare PtrSafe Function TTBrowserOpen Lib "shell32.dll" Alias "ShellExecuteW" ( _
    ByVal hwnd As LongPtr, ByVal verb As LongPtr, ByVal target As LongPtr, _
    ByVal parameters As LongPtr, ByVal directory As LongPtr, ByVal showCmd As Long) As LongPtr
Private Declare PtrSafe Sub TTSleep Lib "kernel32" Alias "Sleep" (ByVal milliseconds As Long)
Private Const TT_TIMEOUT_SECONDS As Long = 60
Private mTTBusy As Boolean

' Copy the existing Convert sheet into this .xlsm before using this module.
' Import the complete monthly export, not an incremental/daily export.
' Never appends to All trades Workbook or changes its pivot tables.
Public Sub InstallEEXTradeTapeButton()
    Dim ws As Worksheet, b As Button
    Set ws = ThisWorkbook.Worksheets("Setting")
    On Error Resume Next
    ws.Buttons("btnImportEEXTradeTape").Delete
    On Error GoTo 0
    Set b = ws.Buttons.Add(ws.Range("D10").Left, ws.Range("D10").Top, 190, 28)
    b.Name = "btnImportEEXTradeTape"
    b.Caption = "Download & Import EEX"
    b.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!ImportEEXTradeTape"
End Sub

Public Sub ImportEEXTradeTape()
    TTRun True
End Sub

Public Sub ImportEEXTradeTapeManual()
    TTRun False
End Sub

Private Sub TTRun(ByVal autoDownload As Boolean)
    Dim previousStatus As Variant
    If mTTBusy Then Exit Sub
    mTTBusy = True
    previousStatus = Application.StatusBar
    On Error GoTo RunFailed
    TTImportCore autoDownload
RunExit:
    Application.StatusBar = previousStatus
    mTTBusy = False
    Exit Sub
RunFailed:
    MsgBox "TradeTape: " & Err.Description, vbExclamation
    Resume RunExit
End Sub

Private Sub TTImportCore(ByVal autoDownload As Boolean)
    Dim wb As Workbook, cv As Worksheet, rpt As Worksheet, src As Workbook, sh As Worksheet
    Dim file As Variant, ext As String, dt As Date, startDate As Date, endDate As Date, tradeDate As Date
    Dim last As Long, oldLast As Long, formulaLast As Long, n As Long, r As Long, j As Long, outRow As Long, matches As Long
    Dim raw As Variant, clean() As Variant, output() As Variant, cats As Variant, amounts(0 To 6) As Double
    Dim hdr As Variant, v As Variant, typ As String, id As String, ids As Object, found As Boolean
    Dim total As Double, opened As Boolean, appChanged As Boolean, prevScreen As Boolean, prevEvents As Boolean
    Dim prevCalc As XlCalculation, prevSecurity As Long, prevAlerts As Boolean, fieldInfo(0 To 13) As Variant
    Dim f As Integer, line As String, useSemi As Boolean, msg As String, complete As Boolean
    Dim reportOld As Variant, reportWritten As Boolean, candidate As Workbook
    On Error GoTo Failed
    Set wb = ThisWorkbook
    On Error Resume Next
    Set cv = wb.Worksheets("Convert")
    Set rpt = wb.Worksheets("EEX Trading Volumes")
    On Error GoTo Failed
    If cv Is Nothing Then Err.Raise vbObjectError + 930, , "Missing Convert sheet. Copy the Convert worksheet from TradeTape Converter.xlsx into this report workbook first."
    If rpt Is Nothing Then Err.Raise vbObjectError + 931, , "Missing EEX Trading Volumes sheet in the report workbook."
    wb.Worksheets("Setting").Calculate
    If Not IsDate(wb.Worksheets("Setting").Range("A3").Value) Then Err.Raise vbObjectError + 910, , "Setting!A3 must be a valid date."
    dt = CDate(wb.Worksheets("Setting").Range("A3").Value)
    startDate = DateSerial(Year(dt), Month(dt), 1)
    endDate = DateAdd("m", 1, startDate)
    For r = 6 To 65
        v = rpt.Cells(r, "B").Value
        If IsDate(v) Then
            If DateSerial(Year(CDate(v)), Month(CDate(v)), 1) = startDate Then
                outRow = r: matches = matches + 1
            End If
        End If
    Next r
    If matches <> 1 Then Err.Raise vbObjectError + 911, , "Expected one report month in B6:B65. Extend the monthly section for 2027."
    hdr = Array("Date", "TradeId", "AssetClass", "Product", "Contract", "EEX Product Code", "OptionType", "OptionStrikePrice", "Quantity", "Price", "ClearingHouse", "TradeType", "Decimals", "Status")
    For j = 0 To 13
        If StrComp(Trim$(CStr(cv.Cells(1, j + 1).Value2)), hdr(j), vbTextCompare) <> 0 Then Err.Raise vbObjectError + 912, , "Convert header mismatch in column " & (j + 1)
    Next j
    If Not cv.Range("AB2").HasFormula Or Not cv.Range("V2").HasFormula Or Not cv.Range("W2").HasFormula Then Err.Raise vbObjectError + 913, , "Convert formulas are missing. Copy the original Convert sheet again."
    If autoDownload Then
        file = TTDownloadInBrowser(startDate, DateAdd("d", -1, endDate))
        If VarType(file) = vbBoolean Then
            If MsgBox("No new, unambiguous TradeTape CSV was detected in the Windows Downloads folder." & vbCrLf & _
                "Check that EEX is logged in, and that the browser has finished downloading." & vbCrLf & _
                "Select the newly downloaded file manually instead?", vbYesNo + vbExclamation) <> vbYes Then Exit Sub
            file = TTChooseFile(startDate)
        End If
    Else
        file = TTChooseFile(startDate)
    End If
    If VarType(file) = vbBoolean Then Exit Sub
    If StrComp(CStr(file), wb.FullName, vbTextCompare) = 0 Then Err.Raise vbObjectError + 914, , "Select the export, not this report workbook."
    ' Read a workbook that is already open without closing or modifying it.
    For Each candidate In Application.Workbooks
        If StrComp(candidate.FullName, CStr(file), vbTextCompare) = 0 Then
            Set src = candidate: Exit For
        End If
    Next candidate
    prevScreen = Application.ScreenUpdating: prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation: prevSecurity = Application.AutomationSecurity
    prevAlerts = Application.DisplayAlerts: appChanged = True
    Application.ScreenUpdating = False: Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.AutomationSecurity = 3 ' Disable macros in source files.
    If src Is Nothing Then
        ext = LCase$(Mid$(CStr(file), InStrRev(CStr(file), ".") + 1))
        If ext = "csv" Then
            f = FreeFile
            Open CStr(file) For Input As #f
            Line Input #f, line
            Close #f: f = 0
            useSemi = (Len(line) - Len(Replace(line, ";", "")) > Len(line) - Len(Replace(line, ",", "")))
            For j = 0 To 13: fieldInfo(j) = Array(j + 1, xlTextFormat): Next j
            Workbooks.OpenText fileName:=CStr(file), Origin:=65001, DataType:=xlDelimited, _
                TextQualifier:=xlTextQualifierDoubleQuote, Comma:=Not useSemi, Semicolon:=useSemi, _
                fieldInfo:=fieldInfo, Local:=False
            Set src = ActiveWorkbook: opened = True
        Else
            Set src = Workbooks.Open(fileName:=CStr(file), UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
            opened = True
        End If
    End If
    Set sh = src.Worksheets(1)
    For j = 0 To 13
        If StrComp(Trim$(CStr(sh.Cells(1, j + 1).Value2)), hdr(j), vbTextCompare) <> 0 Then Err.Raise vbObjectError + 915, , "Export header mismatch at column " & (j + 1) & ". Expected: " & hdr(j) & ". Use the standard TradeTape export."
    Next j
    last = sh.Cells(sh.Rows.count, "B").End(xlUp).Row
    If last < 2 Then Err.Raise vbObjectError + 916, , "The export has no trades."
    raw = sh.Range("A2:N" & last).Value2
    If opened Then src.Close SaveChanges:=False: opened = False
    Set src = Nothing
    ReDim clean(1 To UBound(raw, 1), 1 To 14)
    Set ids = CreateObject("Scripting.Dictionary")
    ids.CompareMode = vbTextCompare
    For r = 1 To UBound(raw, 1)
        If StrComp(Trim$(CStr(raw(r, 14))), "Complete", vbTextCompare) = 0 And _
           StrComp(Trim$(CStr(raw(r, 3))), "Japan Power", vbTextCompare) = 0 Then
            tradeDate = TTReadDate(raw(r, 1))
            If tradeDate < startDate Or tradeDate >= endDate Then Err.Raise vbObjectError + 917, , "A completed Japan Power trade is outside the selected month at export row " & (r + 1) & ". Check the export date range."
            id = Trim$(CStr(raw(r, 2)))
            If Len(id) = 0 Then Err.Raise vbObjectError + 918, , "Missing TradeId at export row " & (r + 1)
            If ids.Exists(id) Then Err.Raise vbObjectError + 919, , "Duplicate TradeId: " & id & ". Check the export before importing."
            ids.Add id, True
            If Not IsNumeric(raw(r, 9)) Then Err.Raise vbObjectError + 920, , "Invalid quantity for " & id
            If CDbl(raw(r, 9)) <= 0 Then Err.Raise vbObjectError + 921, , "Non-positive quantity for " & id
            n = n + 1
            For j = 1 To 14: clean(n, j) = raw(r, j): Next j
            clean(n, 1) = CDbl(tradeDate)
            clean(n, 2) = id
            clean(n, 9) = CDbl(raw(r, 9))
        End If
    Next r
    If n = 0 Then Err.Raise vbObjectError + 922, , "No completed Japan Power trades found. Report left unchanged."
    If n >= cv.Rows.count Then Err.Raise vbObjectError + 923, , "Too many trades for one worksheet."
    If MsgBox("Import " & Format(n, "#,##0") & " completed Japan Power trades for " & Format(startDate, "mmmm yyyy") & "?" & vbCrLf & "Confirm this is the FULL monthly export. Only that month's column C will be replaced.", vbOKCancel + vbQuestion) <> vbOK Then GoTo Cleanup
    ReDim output(1 To n, 1 To 14)
    For r = 1 To n
        For j = 1 To 14: output(r, j) = clean(r, j): Next j
    Next r
    oldLast = cv.Cells(cv.Rows.count, "B").End(xlUp).Row
    formulaLast = cv.Cells(cv.Rows.count, "AB").End(xlUp).Row
    cv.Range("A2:N" & Application.Max(2, oldLast, n + 1)).ClearContents
    cv.Range("B2:B" & (n + 1)).NumberFormat = "@"
    cv.Range("A2").Resize(n, 14).Value2 = output
    cv.Range("AL1:AT2").ClearContents
    If n > 1 Then cv.Range("P2:AC" & (n + 1)).FillDown
    If formulaLast > n + 1 Then cv.Range("P" & (n + 2) & ":AC" & formulaLast).ClearContents
    cv.Calculate
    cats = Array("Day", "Week", "Weekend", "Month", "Quarter", "Season", "Fiscal Year")
    raw = cv.Range("V2:AB" & (n + 1)).Value2
    For r = 1 To n
        v = raw(r, 7)
        If IsError(v) Then Err.Raise vbObjectError + 924, , "Conversion error in AB" & (r + 1) & ". Report left unchanged."
        If Not IsNumeric(v) Then Err.Raise vbObjectError + 925, , "Non-numeric MWh in AB" & (r + 1)
        If CDbl(v) <= 0 Then Err.Raise vbObjectError + 926, , "Zero or negative MWh in AB" & (r + 1) & ". Check multiplier table AG:AJ."
        If IsError(raw(r, 1)) Then Err.Raise vbObjectError + 927, , "Contract type error in V" & (r + 1)
        typ = CStr(raw(r, 1)): found = False
        For j = 0 To 6
            If StrComp(typ, cats(j), vbTextCompare) = 0 Then
                amounts(j) = amounts(j) + CDbl(v): found = True: Exit For
            End If
        Next j
        If Not found Then Err.Raise vbObjectError + 928, , "Unknown contract type: " & typ & " at row " & (r + 1)
        total = total + CDbl(v)
    Next r
    ' Same order as All trades Workbook Sheet3!R73:X73; no write to that workbook.
    cv.Range("AL1").Value = "Month"
    cv.Range("AL2").Value = startDate: cv.Range("AL2").NumberFormat = "mmm-yy"
    For j = 0 To 6
        cv.Cells(1, 39 + j).Value = cats(j)
        cv.Cells(2, 39 + j).Value = amounts(j)
    Next j
    cv.Range("AT1").Value = "Total MWh": cv.Range("AT2").Value = total
    cv.Range("AM2:AT2").NumberFormat = "#,##0.##"
    cv.Range("AL1:AT2").Columns.AutoFit
    wb.Worksheets("Setting").Calculate
    If Not IsDate(wb.Worksheets("Setting").Range("A3").Value) Then Err.Raise vbObjectError + 932, , "Report date changed during import."
    If Format$(CDate(wb.Worksheets("Setting").Range("A3").Value), "yyyymm") <> Format$(startDate, "yyyymm") Then Err.Raise vbObjectError + 932, , "Report month changed during import. Run again."
    reportOld = rpt.Cells(outRow, "C").Formula
    reportWritten = True
    rpt.Cells(outRow, "C").Value2 = total
    rpt.Calculate
    complete = True
    msg = Format(startDate, "mmmm yyyy") & " updated: " & Format(total, "#,##0.##") & " MWh" & vbCrLf & _
          "Completed trades: " & Format(n, "#,##0") & vbCrLf & "Report cell: C" & outRow & vbCrLf & "Breakdown: Convert!AM2:AS2"
    GoTo Cleanup
Failed:
    msg = "TradeTape import failed: " & Err.Description & vbCrLf & "Check the source and try again. The report total is not updated on validation failure."
    On Error Resume Next
    If reportWritten And Not complete Then rpt.Cells(outRow, "C").Formula = reportOld
Cleanup:
    On Error Resume Next
    If f <> 0 Then Close #f
    If opened Then src.Close SaveChanges:=False
    If appChanged Then
        Application.AutomationSecurity = prevSecurity
        Application.DisplayAlerts = prevAlerts
        Application.Calculation = prevCalc
        Application.EnableEvents = prevEvents
        Application.ScreenUpdating = prevScreen
    End If
    On Error GoTo 0
    If Len(msg) > 0 Then
        If complete Then MsgBox msg, vbInformation Else MsgBox msg, vbExclamation
    End If
End Sub


' Ask for a file only when explicitly running manual import or when auto-detection fails.
Private Function TTChooseFile(ByVal startDate As Date) As Variant
    TTChooseFile = Application.GetOpenFilename( _
        "TradeTape export (*.csv;*.xlsx;*.xls),*.csv;*.xlsx;*.xls", , _
        "Select full " & Format$(startDate, "mmmm yyyy") & " TradeTape export")
End Function

' Return the Windows Downloads known folder, including common redirected locations.
Private Function TTDownloadsFolder() As String
    Dim ws As Object, fso As Object, shellApp As Object, folder As Object, p As String
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set shellApp = CreateObject("Shell.Application")
    Set folder = shellApp.Namespace("shell:Downloads")
    If Not folder Is Nothing Then p = folder.Self.path
    If Len(p) = 0 Then
        Set ws = CreateObject("WScript.Shell")
        p = ws.RegRead("HKCU\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders\{374DE290-123F-4565-9164-39C4925E467B}")
        p = ws.ExpandEnvironmentStrings(p)
    End If
    If Len(p) = 0 Then p = Environ$("USERPROFILE") & "\Downloads"
    If fso.FolderExists(p) Then TTDownloadsFolder = p
    On Error GoTo 0
End Function

Private Function TTIsExportName(ByVal fileName As String) As Boolean
    Dim s As String
    s = LCase$(fileName)
    ' Browsers typically add a suffix when tradetape.csv already exists.
    TTIsExportName = (s = "tradetape.csv" Or s Like "tradetape (*).csv" Or s Like "tradetape(*).csv")
End Function

Private Function TTFileReady(ByVal p As String) As Boolean
    Dim h As Integer
    On Error GoTo NotReady
    h = FreeFile
    Open p For Binary Access Read Lock Read Write As #h
    If LOF(h) > 0 Then TTFileReady = True
    Close #h
    Exit Function
NotReady:
    On Error Resume Next
    If h <> 0 Then Close #h
End Function

' Snapshot existing exports BEFORE launching the browser. Only a NEW filename
' is eligible. If a browser overwrites an old file, use the manual fallback.
' A new file must remain unchanged for two seconds and be readable exclusively.
Private Function TTDownloadInBrowser(ByVal firstDay As Date, ByVal lastDay As Date) As Variant
    Dim fso As Object, existing As Object, folder As Object, f As Object
    Dim downloadDir As String, url As String, verb As String, p As String
    Dim previousPath As String, candidate As String, count As Long
    Dim previousSize As Double, currentSize As Double, deadline As Date, stableSince As Date
    Dim result As LongPtr
    TTDownloadInBrowser = False
    downloadDir = TTDownloadsFolder()
    If Len(downloadDir) = 0 Then Exit Function
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set folder = fso.GetFolder(downloadDir)
    Set existing = CreateObject("Scripting.Dictionary")
    existing.CompareMode = vbTextCompare
    For Each f In folder.Files
        If TTIsExportName(f.Name) Then existing(f.path) = True
    Next f
   url = "https://www.eexgrouptouchpoint.com/tradingtools/tradetape/export?" & _
      "startDate=" & Format$(firstDay, "yyyy-mm-dd") & _
      "&endDate=" & Format$(lastDay, "yyyy-mm-dd") & _
      "&search=&OwnerType=0&AssetClasses=Japan+Power"
    verb = "open"
    result = TTBrowserOpen(0, StrPtr(verb), StrPtr(url), 0, 0, 1)
    If result <= 32 Then Err.Raise vbObjectError + 933, , "Windows could not open the EEX export URL in the default browser."
    deadline = DateAdd("s", TT_TIMEOUT_SECONDS, Now)
    Do While Now < deadline
        count = 0: candidate = vbNullString: currentSize = 0
        Set folder = fso.GetFolder(downloadDir)
        For Each f In folder.Files
            If TTIsExportName(f.Name) Then
                If Not existing.Exists(f.path) Then
                    count = count + 1: candidate = f.path: currentSize = f.Size
                End If
            End If
        Next f
        ' Do not guess between simultaneous downloads.
        If count > 1 Then Exit Function
        If count = 1 And currentSize > 0 Then
            If candidate <> previousPath Or currentSize <> previousSize Then
                previousPath = candidate: previousSize = currentSize: stableSince = Now
            ElseIf DateDiff("s", stableSince, Now) >= 2 Then
                If TTFileReady(candidate) Then
                    TTDownloadInBrowser = candidate
                    Exit Function
                End If
            End If
        Else
            previousPath = vbNullString: previousSize = 0
        End If
        Application.StatusBar = "Waiting for new EEX TradeTape CSV in Downloads (" & _
            DateDiff("s", Now, deadline) & "s remaining)..."
        DoEvents
        TTSleep 250
    Loop
End Function

' Accept Excel dates, ISO yyyy-mm-dd[ hh:mm:ss], and unambiguous
' day-first dates (dd/mm/yyyy or dd-mmm-yyyy) from the exported CSV.
' Do not use the PC's US/UK locale to guess numeric date ordering.
Private Function TTReadDate(ByVal v As Variant) As Date
    Dim s As String, a As Variant, parts As Variant, datePart As String, timePart As String
    Dim y As Long, m As Long, d As Long, stamp As Date, k As Long
    If IsError(v) Then Err.Raise vbObjectError + 929, , "Trade date contains an Excel error."
    If IsEmpty(v) Then GoTo Bad
    If VarType(v) = vbDate Then TTReadDate = CDate(v): Exit Function
    If IsNumeric(v) Then
        If CDbl(v) >= 36526 And CDbl(v) < 73051 Then TTReadDate = CDate(CDbl(v)): Exit Function
    End If
    s = Trim$(CStr(v))
    If Len(s) >= 11 Then
        If Mid$(s, 11, 1) = "T" Then Mid$(s, 11, 1) = " "
    End If
    If Right$(s, 1) = "Z" Then s = Left$(s, Len(s) - 1)
    k = InStr(s, " ")
    If k > 0 Then datePart = Left$(s, k - 1): timePart = Trim$(Mid$(s, k + 1)) Else datePart = s
    datePart = Replace(datePart, "/", "-"): datePart = Replace(datePart, ".", "-")
    a = Split(datePart, "-")
    If UBound(a) <> 2 Then GoTo Bad
    If Len(a(0)) = 4 And IsNumeric(a(0)) Then
        y = CLng(a(0)): m = CLng(a(1)): d = CLng(a(2))
    Else
        d = CLng(a(0)): y = CLng(a(2))
        If y < 100 Then y = y + 2000
        If IsNumeric(a(1)) Then
            m = CLng(a(1))
        Else
            m = InStr(1, "JanFebMarAprMayJunJulAugSepOctNovDec", Left$(CStr(a(1)), 3), vbTextCompare)
            If m = 0 Or (m - 1) Mod 3 <> 0 Then GoTo Bad
            m = (m - 1) \ 3 + 1
        End If
    End If
    stamp = DateSerial(y, m, d)
    If Year(stamp) <> y Or Month(stamp) <> m Or Day(stamp) <> d Then GoTo Bad
    If Len(timePart) > 0 Then
        If InStr(timePart, "+") > 0 Or InStr(timePart, "-") > 0 Then GoTo Bad
        ' Preserve clock time as exported; do not shift trade date/time zones.
        parts = Split(timePart, ":")
        If UBound(parts) < 1 Or UBound(parts) > 2 Then GoTo Bad
        If CLng(parts(0)) < 0 Or CLng(parts(0)) > 23 Or CLng(parts(1)) < 0 Or CLng(parts(1)) > 59 Then GoTo Bad
        stamp = stamp + TimeSerial(CLng(parts(0)), CLng(parts(1)), 0)
        If UBound(parts) = 2 Then
            If Val(parts(2)) < 0 Or Val(parts(2)) >= 60 Then GoTo Bad
            stamp = stamp + Val(parts(2)) / 86400#
        End If
    End If
    TTReadDate = stamp: Exit Function
Bad:
    Err.Raise vbObjectError + 929, , "Unrecognized trade date: " & CStr(v) & ". Use the standard export or ISO date format."
End Function

