Option Explicit

Private mRefreshing As Boolean

' Run once after pasting into a standard VBA module.
Public Sub InstallJEPXRefreshButton()
    Dim ws As Worksheet
    Dim btn As Button
    Dim anchor As Range
    On Error GoTo Failed

    Set ws = ThisWorkbook.Worksheets("Setting")
    InstallPeakHolidayCalendar
    FixJEPXDailyAverage

    Set anchor = ws.Range("D2")
    On Error Resume Next
    ws.Buttons("btnRefreshAllQueries").Delete
    On Error GoTo Failed
    Set btn = ws.Buttons.Add(anchor.Left, anchor.Top, 160, 30)
    With btn
        .Name = "btnRefreshAllQueries"
        .Caption = "Refresh All Queries"
        .OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!RefreshReportQueries"
        .Placement = xlFreeFloating
    End With
    ws.Activate
    MsgBox "JEPX daily and all monthly formulas fixed; refresh button installed. Save the workbook as XLSM.", vbInformation
    Exit Sub
Failed:
    MsgBox "Installation failed: " & Err.Description, vbExclamation
End Sub

' Button macro: uses Excel's built-in Refresh All, including the data model.
Public Sub RefreshReportQueries()
    Dim oldScreen As Boolean
    Dim oldStatus As Variant
    Dim message As String
    Dim Failed As Boolean
    Dim cn As WorkbookConnection
    Dim changed As Collection
    Dim oldBackground As Collection
    Dim bg As Boolean
    Dim i As Long
    Dim deadline As Date
    Dim ws As Worksheet
    Dim qt As QueryTable
    Dim busy As Boolean

    If mRefreshing Then Exit Sub
    mRefreshing = True
    oldScreen = Application.ScreenUpdating
    oldStatus = Application.StatusBar
    Set changed = New Collection
    Set oldBackground = New Collection
    On Error GoTo Failed

    Application.ScreenUpdating = False
    Application.StatusBar = "Calculating report settings..."
    Application.CalculateFull
    If Not IsDate(ThisWorkbook.Worksheets("Setting").Range("A3").Value) Then
        Err.Raise vbObjectError + 101, , "Setting!A3 must contain a valid date."
    End If

    ' Disable background mode where the connection supports it.
    ' Restore original settings afterward. Model connections may not support it.
    For Each cn In ThisWorkbook.Connections
        If cn.Type = xlConnectionTypeOLEDB Then
            On Error Resume Next
            Err.Clear
            bg = cn.OLEDBConnection.BackgroundQuery
            If Err.Number = 0 Then
                Err.Clear
                cn.OLEDBConnection.BackgroundQuery = False
                If Err.Number = 0 Then
                    changed.Add cn
                    oldBackground.Add bg
                End If
            End If
            Err.Clear
            On Error GoTo Failed
        ElseIf cn.Type = xlConnectionTypeODBC Then
            On Error Resume Next
            Err.Clear
            bg = cn.ODBCConnection.BackgroundQuery
            If Err.Number = 0 Then
                Err.Clear
                cn.ODBCConnection.BackgroundQuery = False
                If Err.Number = 0 Then
                    changed.Add cn
                    oldBackground.Add bg
                End If
            End If
            Err.Clear
            On Error GoTo Failed
        End If
    Next cn

    Application.StatusBar = "Refreshing all report queries..."
    ThisWorkbook.RefreshAll
    Application.CalculateUntilAsyncQueriesDone

    ' Wait for any remaining worksheet background queries.
    deadline = DateAdd("n", 5, Now)
    Do
        busy = False
        For Each ws In ThisWorkbook.Worksheets
            For Each qt In ws.QueryTables
                If qt.Refreshing Then busy = True
            Next qt
        Next ws
        If Not busy Then Exit Do
        If Now >= deadline Then
            Err.Raise vbObjectError + 102, , "A background query is still running. Check Queries & Connections."
        End If
        DoEvents
    Loop
    Call UpdateEEXTradingVolumesAfterRefresh
    Application.StatusBar = "Recalculating report formulas..."
    Application.CalculateFull
    message = "Refresh All and recalculation finished for " & _
              Format(ThisWorkbook.Worksheets("Setting").Range("A3").Value, "mmmm yyyy") & "." & vbCrLf & _
              "Check Data > Queries & Connections for any source-specific errors."
    GoTo Cleanup
Failed:
    Failed = True
    message = "Refresh did not complete normally: " & Err.Description
Cleanup:
    On Error Resume Next
    For i = 1 To changed.count
        Set cn = changed(i)
        If cn.Type = xlConnectionTypeOLEDB Then
            cn.OLEDBConnection.BackgroundQuery = CBool(oldBackground(i))
        ElseIf cn.Type = xlConnectionTypeODBC Then
            cn.ODBCConnection.BackgroundQuery = CBool(oldBackground(i))
        End If
    Next i
    Application.StatusBar = oldStatus
    Application.ScreenUpdating = oldScreen
    mRefreshing = False
    On Error GoTo 0
    If Failed Then
        MsgBox message, vbExclamation
    Else
        ReportBuildStageOK = True
        MsgBox message, vbInformation
    End If
End Sub

' Install the EEX peak-day exclusions for 2026 and 2027 only.
Private Sub InstallPeakHolidayCalendar()
    Dim ws As Worksheet, dates As Variant, i As Long, n As Long
    Set ws = ThisWorkbook.Worksheets("Setting")
    If ws.Range("H1").Value = "EEX peak holidays" Then Exit Sub
    If Application.CountA(ws.Range("H1:H100")) > 0 Then
        Err.Raise vbObjectError + 103, , "Setting!H1:H100 is occupied. Move its contents before installing."
    End If
    dates = Split("20260101 20260102 20260112 20260211 20260223 20260320 20260429 20260504 20260505 20260506 20260720 20260811 20260921 20260922 20260923 20261012 20261103 20261123 20261231 20270101 20270111 20270211 20270223 20270322 20270429 20270503 20270504 20270505 20270719 20270811 20270920 20270923 20271011 20271103 20271123 20271231", " ")
    ws.Range("H1").Value = "EEX peak holidays"
    For i = LBound(dates) To UBound(dates)
        n = CLng(dates(i))
        ws.Cells(i + 2, 8).Value = DateSerial(n \ 10000, (n \ 100) Mod 100, n Mod 100)
    Next i
    ws.Range("H2:H100").NumberFormat = "dd-mmm-yyyy"
    ws.Columns("H").ColumnWidth = 20
End Sub

' Get the appropriate daily row of a query, matching the report's date headers.
' Convert missing/non-numeric source values to blanks BEFORE XLOOKUP.
Private Function DailyVector(ByVal tableName As String, ByVal sourceRow As Long) As String
    Dim dataRow As String
    dataRow = "INDEX(" & tableName & "[#Data]," & sourceRow & ",0)"
    DailyVector = "IFERROR(XLOOKUP(TEXT(dates,""d-mmm-yy"")," & tableName & _
        "[#Headers],IF(ISNUMBER(" & dataRow & ")," & dataRow & ",""""),""""),"""")"
End Function

' One-time repair. Retains the existing daily Baseload grid and all chart ranges.
Public Sub FixJEPXDailyAverage()
    Dim ws As Worksheet, r As Long, c As Long
    Dim tableName As String, dateCell As String, f As String
    Dim common As String, p As String, o As String, b As String, guard As String
    Dim formulas(1 To 9, 1 To 31) As Variant
    Dim monthly(1 To 9, 1 To 3) As Variant

    Set ws = ThisWorkbook.Worksheets("JEPX D avg")
    ' Exclude weekend and EEX calendar holidays; do not count blank date columns.
    common = "LET(dates,$B$1:$AF$1,peakDay,--(ISNUMBER(dates)*(WEEKDAY(IF(ISNUMBER(dates),dates,1),2)<=5)*(COUNTIF(Setting!$H$2:$H$100,dates)=0)),"
    guard = "IF(OR(YEAR(Setting!$A$3)<2026,YEAR(Setting!$A$3)>2027),NA(),"
    For r = 2 To 10
        tableName = CStr(ws.Cells(r, 1).Value) & "_fizz"
        For c = 2 To 32
            dateCell = ws.Cells(1, c).Address(RowAbsolute:=True, ColumnAbsolute:=False)
            f = "=IF(" & dateCell & "="""","""",IFERROR(LET(pos,MATCH(TEXT(" & dateCell & _
                ",""d-mmm-yy"")," & tableName & "[#Headers],0),IF(ISNUMBER(INDEX(" & _
                tableName & "[#Data],1,pos)),INDEX(" & tableName & "[#Data],1,pos),"""")),""""))"
            formulas(r - 1, c - 1) = f
        Next c
        b = "$B" & r & ":$AF" & r
        p = DailyVector(tableName, 2)
        o = DailyVector(tableName, 3)
        monthly(r - 1, 1) = "=IF(COUNT(" & b & ")=0,"""",AVERAGE(" & b & "))"
        monthly(r - 1, 2) = "=" & guard & common & "peakPrice," & p & _
            ",IFERROR(AVERAGE(FILTER(peakPrice,peakDay*ISNUMBER(peakPrice))),"""")))"
        ' Off-Peak is the complement of Peakload: 12 hours on peak days,
        ' and all 24 hours (Baseload) on weekends/holidays.
        ' Use only dates with a numeric value for the relevant load.
        monthly(r - 1, 3) = "=" & guard & common & "basePrice," & b & _
            ",offPrice," & o & ",valid,ISNUMBER(dates)*IF(peakDay,ISNUMBER(offPrice),ISNUMBER(basePrice))," & _
            "IFERROR(SUM(IF(valid,IF(peakDay,offPrice,2*IF(ISNUMBER(basePrice),basePrice,0)),0))/SUM(valid*(2-peakDay)),"""")))"
    Next r

    ws.Range("B2:B10").ClearContents
    ws.Range("B2:AF10").ClearContents
    ws.Range("B2:AF10").Formula2 = formulas
    ws.Range("AH6:AJ14").Formula2 = monthly
    ws.Range("AH6:AJ14").NumberFormat = "0.00"
    Application.CalculateFull
End Sub

