Attribute VB_Name = "InvoiceExcelOnly"
Option Explicit

' Run once to add a Form Control button to Settings.
Public Sub InstallExcelOnlyButton()
    Dim ws As Worksheet, btn As Button
    On Error GoTo Failed
    Set ws = ThisWorkbook.Worksheets("Settings")
    On Error Resume Next
    ws.Buttons("btnGenerateExcelOnly").Delete
    On Error GoTo Failed
    Set btn = ws.Buttons.Add(ws.Range("B24").Left, ws.Range("B24").Top, 190, 38)
    With btn
        .Name = "btnGenerateExcelOnly"
        .Caption = "Generate Trade Excel Only"
        .OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!GenerateExcelOnly"
        .Placement = xlFreeFloating
    End With
    MsgBox "Excel-only button added to Settings. Save the generator.", vbInformation
    Exit Sub
Failed:
    MsgBox "Could not install button: " & Err.Description, vbCritical
End Sub

Public Sub GenerateExcelOnly()
    Dim wsSettings As Worksheet, wsData As Worksheet, wsClient As Worksheet
    Dim choice As Variant, clientChoice As Variant, kind As Long
    Dim invoiceMonth As Date, clientFilter As String, clientName As String, invoiceRef As String
    Dim r As Long, endRow As Long, lastRow As Long, groups As Long
    On Error GoTo Failed
    Set wsSettings = ThisWorkbook.Worksheets("Settings")
    Set wsClient = ThisWorkbook.Worksheets("Client Setting")
    If Not IsDate(wsSettings.Range("B2").Value) Then
        Err.Raise vbObjectError + 4300, , "Invalid billing month in Settings!B2."
    End If
    invoiceMonth = CDate(wsSettings.Range("B2").Value)
    choice = Application.InputBox("Choose invoice type for " & Format$(invoiceMonth, "mmmm yyyy") & ":" & vbCrLf & _
        "1 = GST" & vbCrLf & "2 = Non-GST" & vbCrLf & "3 = VGMJ", "Trade Excel only", Type:=1)
    If VarType(choice) = vbBoolean Then Exit Sub
    If choice <> 1 And choice <> 2 And choice <> 3 Then
        MsgBox "Please enter 1, 2 or 3.", vbExclamation
        Exit Sub
    End If
    kind = CLng(choice)
    Set wsData = ExcelOnlySource(kind, invoiceMonth)
    If wsData Is Nothing Then Exit Sub
    If StrComp(Trim$(CStr(wsData.Range("A1").Value2)), "File Ref", vbTextCompare) <> 0 Or _
       StrComp(Trim$(CStr(wsData.Range("T1").Value2)), "Client", vbTextCompare) <> 0 Then
        Err.Raise vbObjectError + 4301, , "Selected sheet must have File Ref in A1 and Client in T1."
    End If
    If kind = 3 Then
        If Not IsDate(wsSettings.Range("A2").Value) Then
            Err.Raise vbObjectError + 4302, , "Invalid VGMJ invoice date in Settings!A2."
        End If
        If Format$(DateAdd("m", -1, CDate(wsSettings.Range("A2").Value)), "yyyymm") <> Format$(invoiceMonth, "yyyymm") Then
            Err.Raise vbObjectError + 4303, , "VGMJ uses A2 minus one month for its output folder. Check that A2 and B2 agree."
        End If
    End If
    clientChoice = Application.InputBox("Enter the exact client name from column T, or leave blank for all clients." & vbCrLf & _
        "Only clients enabled in Client Setting column B are exported.", "Select client", Type:=2)
    If VarType(clientChoice) = vbBoolean Then Exit Sub
    clientFilter = Trim$(CStr(clientChoice))
    If MsgBox("Source: " & wsData.Parent.Name & " / " & wsData.Name & vbCrLf & _
        "Billing month: " & Format$(invoiceMonth, "mmmm yyyy") & vbCrLf & _
        "Client: " & IIf(clientFilter = "", "All", clientFilter) & vbCrLf & vbCrLf & _
        "Only trade Excel files will be generated. Existing files are skipped." & vbCrLf & _
        "Continue?", vbYesNo + vbQuestion, "Confirm Excel-only export") <> vbYes Then Exit Sub
    lastRow = wsData.Cells(wsData.Rows.Count, "T").End(xlUp).Row
    r = 2
    Do While r <= lastRow
        invoiceRef = Trim$(CStr(wsData.Cells(r, "AH").Value2))
        If invoiceRef <> "" Then
            clientName = Trim$(CStr(wsData.Cells(r, "T").Value2))
            If clientName = "" Then Err.Raise vbObjectError + 4304, , "Missing client at row " & r
            endRow = r
            Do While endRow < lastRow
                If Trim$(CStr(wsData.Cells(endRow + 1, "AH").Value2)) <> "" Then Exit Do
                If StrComp(Trim$(CStr(wsData.Cells(endRow + 1, "T").Value2)), clientName, vbTextCompare) <> 0 Then Exit Do
                endRow = endRow + 1
            Loop
            If clientFilter = "" Or StrComp(clientFilter, clientName, vbTextCompare) = 0 Then
                groups = groups + 1
                Select Case kind
                    Case 1: Module3.ExportGSTTradeOnly wsClient, clientName, invoiceRef, wsData, r, endRow
                    Case 2: Module4.ExportNonGSTTradeOnly wsClient, clientName, invoiceRef, wsData, r, endRow
                    Case 3: Module5.ExportVGMJTradeOnly wsClient, clientName, invoiceRef, wsData, r, endRow
                End Select
            End If
            r = endRow + 1
        Else
            r = r + 1
        End If
    Loop
    If groups = 0 Then
        MsgBox "No matching invoice groups found. Check column AH (invoice ref) and column T (client).", vbExclamation
    Else
        MsgBox "Excel-only run finished. Invoice groups checked: " & groups & vbCrLf & _
            "Disabled clients and existing files were skipped. Check the output folder and any individual error messages.", vbInformation
    End If
    Exit Sub
Failed:
    MsgBox "Excel-only run stopped: " & Err.Description, vbCritical
End Sub

Private Function ExcelOnlySource(ByVal kind As Long, ByVal invoiceMonth As Date) As Worksheet
    Dim wb As Workbook, sourceWB As Workbook, ws As Worksheet, filterWS As Worksheet
    Dim pattern As String, n As String, matches As Long, selected As Worksheet, monthMatches As Boolean
    Select Case kind
        Case 1: pattern = "vgm invoice gst"
        Case 2: pattern = "vgm invoice system"
        Case 3: pattern = "invoice data"
    End Select
    For Each wb In Application.Workbooks
        If InStr(1, wb.Name, pattern, vbTextCompare) > 0 Then
            monthMatches = True
            If kind = 3 Then
                monthMatches = False
                Set filterWS = Nothing
                On Error Resume Next
                Set filterWS = wb.Worksheets("Filter Setting")
                On Error GoTo 0
                If Not filterWS Is Nothing Then
                    If IsDate(filterWS.Range("A1").Value) Then
                        monthMatches = (Format$(CDate(filterWS.Range("A1").Value), "yyyymm") = Format$(invoiceMonth, "yyyymm"))
                    End If
                End If
            End If
            If monthMatches Then
                If Not sourceWB Is Nothing Then
                    MsgBox "Multiple matching workbooks are open. Close the extra copies and try again.", vbExclamation
                    Exit Function
                End If
                Set sourceWB = wb
            End If
        End If
    Next wb
    If sourceWB Is Nothing Then
        MsgBox "Open the correct workbook containing '" & pattern & "' for " & Format$(invoiceMonth, "mmmm yyyy") & "." & vbCrLf & _
            "For VGMJ, Filter Setting!A1 must match Settings!B2.", vbExclamation
        Exit Function
    End If
    If kind = 3 Then
        On Error Resume Next
        Set ExcelOnlySource = sourceWB.Worksheets("VGMJ")
        On Error GoTo 0
        If ExcelOnlySource Is Nothing Then MsgBox "VGMJ sheet not found.", vbExclamation
        Exit Function
    End If
    frmSelectSheet.cboSheets.Clear
    frmSelectSheet.SelectedSheet = ""
    For Each ws In sourceWB.Worksheets
        n = LCase$(ws.Name)
        If InStr(n, LCase$(Format$(invoiceMonth, "mmmm yyyy"))) > 0 Or _
           InStr(n, LCase$(Format$(invoiceMonth, "mmm yyyy"))) > 0 Or _
           InStr(n, LCase$(Format$(invoiceMonth, "mmmm yy"))) > 0 Or _
           InStr(n, LCase$(Format$(invoiceMonth, "mmm yy"))) > 0 Then
            matches = matches + 1
            Set selected = ws
            frmSelectSheet.cboSheets.AddItem ws.Name
        End If
    Next ws
    If matches = 0 Then
        MsgBox "No matching monthly sheet in " & sourceWB.Name, vbExclamation
        Exit Function
    ElseIf matches > 1 Then
        frmSelectSheet.Show
        If frmSelectSheet.SelectedSheet = "" Then Exit Function
        Set selected = sourceWB.Worksheets(frmSelectSheet.SelectedSheet)
    End If
    Set ExcelOnlySource = selected
End Function
